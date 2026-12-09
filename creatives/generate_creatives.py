# -*- coding: utf-8 -*-
"""
批量读取 产品名.xlsx → 按 pitch.txt 写创意 → 把 产品详情.xlsx 介绍改写进提示词 → 调用大模型 → 导出 CSV

规则：pitch.txt 学搜狗前台能转化的卡（通顺、1组{}、2段卖点优先）；产品场景词与痛点由软件介绍动态注入。
校验不得把已经读得通的标题改回「一键下载_电脑客户端_立即下载」填空。
"""

from __future__ import annotations

import argparse
import csv
import json
import os
import re
import sys
import time
from dataclasses import dataclass, field
from pathlib import Path

from dotenv import load_dotenv

ROOT = Path(__file__).resolve().parent
PROJECT_ROOT = ROOT.parent
DEFAULT_PRODUCT_XLSX = PROJECT_ROOT / "产品名.xlsx"
DEFAULT_PRODUCT_DETAILS = PROJECT_ROOT / "产品详情.xlsx"
DEFAULT_PITCH = ROOT / "pitch.txt"
DEFAULT_BLOCKLIST = ROOT / "blocklist"
DEFAULT_OUTPUT = ROOT / "creatives.csv"

# 腾讯投放后台硬限制（与 data_loader.clean_copy 对齐：去空白后按字符计）
PLATFORM_TITLE_MAX = 30
PLATFORM_DESC_COMBINED_MAX = 80
SPECIAL_CHARS_RE = re.compile(r"[\[\]【】<>《》#@*$^|\\~`]")

# 违禁词命中后优先本地替换（blocklist 命中时的兜底）
BANNED_REPLACEMENTS = {
    "第一": "6亿用户的选择",
    "NO.1": "8亿用户的选择",
    "No.1": "6亿用户的选择",
    "no.1": "6亿用户的选择",
    "首选": "热门之选",
    "顶级": "专业级",
    "顶尖": "专业",
    "官方": "正版",
    "官网": "下载站",
    "免费": "便捷",
    "绝对": "切实",
    "完全": "充分",
    "手机": "电脑",
    "在线": "电脑端",
    "安卓": "PC",
    "ios": "PC",
    "IOS": "PC",
    "苹果": "PC端",
}

HANZI_RE = re.compile(r"[\u4e00-\u9fff\u3400-\u4dbf]")
BRACE_TERM_RE = re.compile(r"\{([^{}]+)\}")
TITLE_RIGHT_CTA = (
    "立即下载",
    "一键下载",
    "马上下载",
    "正版下载",
    "立即安装",
    "马上安装",
    "现在下载",
    "立刻下载",
)
_CTA_ONLY_MIDS = frozenset(
    TITLE_RIGHT_CTA
    + (
        "新版下载",
        "电脑版下载",
        "Win版下载",
        "正版下载",
        "立即下载",
        "一键下载",
        "马上安装",
        "马上下载",
        "现在下载",
        "立刻下载",
        "电脑版安装",
        "一键安装",
    )
)
DESC2_CTA_WORDS = ("立即", "马上", "现在", "立刻")
DESC2_CTA_PHRASES = (
    "立即下载",
    "一键下载",
    "马上安装",
    "立即安装",
    "马上下载",
    "现在下载",
    "立刻安装",
    "现在安装",
    "立刻下载",
)
VAGUE_WORDS = ("好用", "强大")
SPOKEN_MARKERS = (
    "想在",
    "要在",
    "就装",
    "这款",
    "随时",
    "就能",
    "装客户端",
    "在电脑上",
    "在电脑安装",
    "在电脑装",
    "装了",
    "装上",
    "让你",
    "帮你",
    "给你",
    "一下",
    "然后",
    "之后",
)
INTENT_CYCLE = (
    "直接下载",
    "找不到入口",
    "要新版本",
    "只要电脑版",
    "安装失败",
    "打不开",
)
INDUSTRY_FALLBACKS = (
    "电脑软件",
    "办公软件",
    "应用软件",
    "PC软件",
    "桌面软件",
    "Win软件",
    "电脑应用",
    "客户端软件",
)
YEAR_RE = re.compile(r"20\d{2}")
DESC2_DIFF_WORDS = (
    "绿色",
    "无广告",
    "离线",
    "兼容",
    "无捆绑",
    "纯净",
    "电脑版",
    "稳定",
    "Win",
    "无插件",
    "轻量",
    "无弹窗",
    "秒装",
    "占用小",
    "Win11",
    "无多余",
    "正版",
    "支持",
    "全格式",
    "4K",
    "街景",
    "同步",
    "备份",
    "解压",
    "教学",
    "本地",
    "大屏",
    "不掉速",
)
PROMO_WORDS = ("优惠", "领券", "领劵", "立减", "折扣", "限时", "秒杀", "促销")
DEFAULT_TITLE_SEPS = ("-", "_")
# 按意图轮换：第一段钩子 + 中段场景（跟 pitch：下载为主，少写极速/入口）
INTENT_HOOK_TEMPLATES = (
    "{p}一键下载",
    "2026新版{p}下载",
    "一键安装{p}",
    "{p}即刻下载",
    "{p}3秒下载",
    "{p}新版下载",
    "{p}一键安装",
    "即刻下载",
    "3秒下载",
    "一键安装",
    "{p}马上安装",
    "{p}极速下载",
)
TITLE_TRIGGER_WORDS = ("一键", "即刻", "新版", "下载", "安装", "修复", "极速")
INTENT_MID_EXTRAS = (
    "电脑客户端",
    "最新版下载",
    "Win版下载",
    "电脑版下载",
    "桌面客户端",
    "正版下载",
    "电脑端下载",
    "Win版安装",
    "最新客户端",
    "电脑安装包",
    "PC端下载",
    "桌面版安装",
    "电脑版安装",
    "Win客户端",
    "大屏畅用",
    "稳定连接",
    "闪退修复版",
)
# 仅适用于 CAD/看图 类产品名
IMAGE_VIEW_TERMS = ("专业看图", "快速出图", "图纸", "DWG", "DXF", "CAD")
CAD_PRODUCT_HINTS = ("CAD", "cad", "看图", "图纸", "DWG", "dwg")
# 商家/接单类场景词，勿套到非商家产品
ORDER_TERMS = ("高效接单", "大屏管理")
MERCHANT_PRODUCT_HINTS = ("接单", "商家", "外卖", "店铺", "店管家")
# pitch 规则4：禁止引向手机/在线/安卓/苹果（允许「消息不同步」等 PC 痛点表述）
MOBILE_PROMO_TERMS = (
    "手机版",
    "安卓下载",
    "苹果下载",
    "安卓版",
    "苹果版",
    "在线网页",
    "在线版",
    "在线下载",
)
DESC2_INDUSTRY_MARKERS = (
    "电脑版",
    "聊天",
    "看图",
    "远程",
    "协作",
    "桌面",
    "PC",
    "Win",
    "大屏",
    "消息",
    "通话",
    "办公",
)
TITLE_PAD_NEUTRAL = (
    "稳定", "新版", "电脑", "专业", "一键",
    "客户端", "装包", "桌面", "Win版", "秒装",
)
TITLE_PAD_TINY = ("版", "包", "端", "装", "用", "键", "步")
PURE_TITLE_HOOKS = (
    "一键下载",
    "即刻下载",
    "3秒下载",
    "一键安装",
    "2026新版",
    "即刻安装",
    "1键安装",
    "3秒一键",
    "一键修复",
    "新版下载",
    "马上安装",
    "一键上手",
)
TITLE_SCENE_MARKERS = (
    "电脑", "PC", "Win", "大屏", "桌面", "专业", "版", "高效", "快速",
    "稳定", "出图", "接单", "管理", "修复", "下载", "客户端",
    "安装包", "办公", "授课",
)
DESC2_DIFF_PREFIXES = (
    "支持全格式",
    "纯净无弹窗",
    "兼容Win11",
    "秒级解开",
    "超大空间",
    "实时同步",
    "全格式本地",
    "无捆绑安装",
    "正版纯净",
    "离线可用",
    "轻量秒装",
    "无多余组件",
    "稳定兼容Win",
    "大屏流畅",
)


@dataclass
class ProductProfile:
    category: str
    label: str
    scene_terms: tuple[str, ...]
    pain_points: tuple[str, ...]
    industry_words: tuple[str, ...]
    forbidden_terms: tuple[str, ...]
    mobile_primary: bool = False
    pc_note: str = ""


_CATEGORY_DEFS: tuple[dict, ...] = (
    {
        "id": "chat_social",
        "label": "社交聊天",
        "name_hints": (
            "微信", "陌陌", "探探", "伊对", "钉钉", "飞书", "Soul", "soul", "TIM",
            "企业微信", "TT语音", "MOMO陌陌",
        ),
        "intro_hints": ("聊天", "通讯", "消息", "社交", "视频通话", "语音", "好友"),
        "scene_terms": (
            "大屏收消息传文件更方便", "电脑语音视频通话更清晰", "消息同步到桌面更清楚",
            "大屏看聊天记录更清楚", "电脑传文件收图片更顺", "桌面收发语音图片视频",
            "多人通话在电脑上更稳", "文件助手大屏传文档",
            "电脑登录收消息不漏", "桌面拖文件秒发送",
            "大屏开会语音更清楚", "聊天记录电脑上更好找",
            "电脑收图片视频更顺", "桌面同步消息不掉线",
        ),
        "pain_points": (
            "电脑不能聊天", "消息不同步", "电脑端无法登录", "搜不到下载入口",
            "安装失败", "电脑版打不开", "只要电脑版", "旧版无法登录",
        ),
        "industry_words": ("电脑聊天软件", "社交软件", "即时通讯", "桌面通讯", "电脑社交"),
        "forbidden_extra": IMAGE_VIEW_TERMS + ORDER_TERMS + ("远程桌面", "专业剪辑", "电脑看片"),
    },
    {
        "id": "cad_view",
        "label": "CAD/看图",
        "name_hints": ("CAD", "cad", "看图", "图纸", "DWG", "dwg", "浩辰", "CAD快速看图"),
        "intro_hints": ("CAD", "图纸", "DWG", "DXF", "看图", "工程图"),
        "scene_terms": (
            "电脑专业看图", "快速出图", "图纸打开", "电脑版下载", "CAD看图", "工程图纸",
            "Win看图", "桌面看图", "电脑出图", "图纸预览",
        ),
        "pain_points": (
            "图纸打不开", "CAD文件无法打开", "看图软件找不到", "搜不到下载入口",
            "安装失败", "图纸显示不全", "只要电脑版", "旧版打不开图纸",
        ),
        "industry_words": ("CAD看图", "看图软件", "工程图纸软件", "电脑看图", "图纸工具"),
        "forbidden_extra": ORDER_TERMS + ("远程桌面", "电脑聊天", "高效接单"),
    },
    {
        "id": "remote",
        "label": "远程/协作",
        "name_hints": (
            "todesk", "ToDesk", "向日葵", "TeamViewer", "RustDesk", "远程", "小鱼易连",
            "easyconnect", "EasyConnect", "腾讯会议", "zoom",
        ),
        "intro_hints": ("远程", "控制", "内网", "穿透", "桌面", "协作", "会议"),
        "scene_terms": (
            "远程桌面", "电脑远程控制", "稳定连接", "电脑版下载", "大屏协作", "远程协助",
            "Win远控", "桌面远控", "电脑开会", "远程办公",
        ),
        "pain_points": (
            "远程连接不稳定", "搜不到下载入口", "安装失败", "电脑远程用不了",
            "远控连不上", "只要电脑版", "会议打不开", "旧版连不上",
        ),
        "industry_words": ("远程软件", "远程控制软件", "远程桌面工具", "电脑远控", "协作软件"),
        "forbidden_extra": IMAGE_VIEW_TERMS + ORDER_TERMS + ("电脑聊天", "专业剪辑"),
    },
    {
        "id": "input_method",
        "label": "输入法",
        "name_hints": ("输入法", "五笔", "拼音", "极点", "搜狗五笔", "搜狗拼音", "微信输入法"),
        "intro_hints": ("输入", "打字", "五笔", "拼音", "词库", "键盘"),
        "scene_terms": (
            "电脑打字", "Win输入法", "桌面输入", "电脑版下载", "电脑输入法", "大屏打字",
            "Win打字", "词库输入", "电脑五笔", "桌面拼音",
        ),
        "pain_points": (
            "电脑打字不顺", "输入法找不到", "搜不到下载入口", "安装失败",
            "词库不全", "只要电脑版", "输入法打不开", "旧版打字慢",
        ),
        "industry_words": ("输入法", "电脑输入法", "打字工具", "Win输入法", "桌面输入法"),
        "forbidden_extra": IMAGE_VIEW_TERMS + ORDER_TERMS + ("远程桌面", "电脑聊天", "专业剪辑"),
    },
    {
        "id": "security_system",
        "label": "安全/驱动/系统工具",
        "name_hints": (
            "杀毒", "安全卫士", "驱动", "重装", "鲁大师", "优化", "清理", "压缩", "解压", "Everything",
            "DiskGenius", "Blender",
        ),
        "intro_hints": ("杀毒", "病毒", "驱动", "硬件", "系统", "优化", "清理", "防护", "磁盘", "文件搜索"),
        "scene_terms": (
            "电脑防护", "驱动匹配", "系统优化", "电脑版下载", "Win版下载", "稳定运行",
            "电脑清理", "硬件检测", "Win解压", "桌面压缩",
        ),
        "pain_points": (
            "电脑卡顿", "驱动缺失", "搜不到下载入口", "安装失败", "软件打不开",
            "只要电脑版", "系统太慢", "压缩包打不开",
        ),
        "industry_words": ("电脑工具", "系统工具", "安全软件", "驱动工具", "Win工具"),
        "forbidden_extra": IMAGE_VIEW_TERMS + ORDER_TERMS + ("远程桌面", "电脑聊天", "专业剪辑"),
    },
    {
        "id": "video_media",
        "label": "视频/直播/影音",
        "name_hints": (
            "剪辑", "直播", "视频", "优酷", "哔哩", "B站", "K歌", "全民K歌", "斗鱼", "人人视频", "咪咕", "iTunes",
            "爱拍", "爱奇艺", "腾讯视频", "虎牙", "PotPlayer", "potplayer", "播放器",
        ),
        "intro_hints": ("视频", "直播", "剪辑", "播放", "影音", "音乐", "看片", "UP主"),
        "scene_terms": (
            "电脑看片", "大屏播放", "电脑剪辑", "电脑版下载", "桌面播放", "Win版下载",
            "电脑直播", "桌面开播", "大屏看片", "Win剪辑",
        ),
        "pain_points": (
            "电脑看片卡顿", "搜不到下载入口", "安装失败", "只要电脑版",
            "播放打不开", "直播开不了", "旧版卡顿", "剪辑软件找不到",
        ),
        "industry_words": ("视频软件", "影音播放器", "剪辑工具", "电脑播放器", "直播工具"),
        "forbidden_extra": IMAGE_VIEW_TERMS + ORDER_TERMS + ("远程桌面", "电脑聊天"),
    },
    {
        "id": "short_drama",
        "label": "短剧/追剧",
        "name_hints": ("短剧", "红果", "微短剧", "剧场", "红果免费短剧", "红果短剧"),
        "intro_hints": ("短剧", "追剧", "剧场", "连载", "剧集", "看剧"),
        "scene_terms": (
            "电脑大屏追剧更沉浸", "桌面看短剧不伤眼", "缓存离线接着看",
            "高清连载更新更快", "全屏追剧不卡顿", "电脑追热门短剧",
            "桌面刷剧更方便", "大屏看全集更清楚", "Win上看剧不闪退",
            "电脑缓存下集更稳", "全屏连播更流畅", "桌面追更新更及时",
            "大屏沉浸看剧情", "电脑看剧音画更稳", "桌面收藏短剧更好找",
            "Win全屏追剧更清楚", "电脑追更不漏集", "桌面连播到大结局",
        ),
        "pain_points": (
            "电脑上看剧卡顿", "搜不到下载入口", "安装失败", "只要电脑版",
            "剧集打不开", "缓存失败", "旧版闪退", "找不到电脑版",
        ),
        "industry_words": ("短剧软件", "追剧工具", "电脑看剧", "桌面剧场", "短剧客户端"),
        "forbidden_extra": IMAGE_VIEW_TERMS + ORDER_TERMS + ("远程桌面", "电脑聊天", "高效接单"),
    },
    {
        "id": "merchant",
        "label": "商家/外卖后台",
        "name_hints": ("商家", "外卖", "饿了么", "美团", "千牛", "1688", "店管家", "接单"),
        "intro_hints": ("商家", "外卖", "店铺", "接单", "订单", "经营", "后台"),
        "scene_terms": (
            "电脑接单", "大屏看单", "店铺管理", "电脑版下载", "电脑经营", "桌面后台",
            "Win看单", "电脑管店", "桌面接单", "店铺后台",
        ),
        "pain_points": (
            "电脑看单不便", "漏单错单", "搜不到下载入口", "安装失败",
            "只要电脑版", "后台打不开", "旧版不好用", "电脑端登不上",
        ),
        "industry_words": ("外卖商家助手", "商家后台", "店铺管理工具", "电脑接单", "店铺助手"),
        "forbidden_extra": IMAGE_VIEW_TERMS + ("远程桌面", "电脑聊天", "专业剪辑"),
    },
    {
        "id": "education",
        "label": "教育/网课",
        "name_hints": ("classin", "ClassIn", "教学", "网课", "课堂", "学习通", "小鹅通"),
        "intro_hints": ("教学", "网课", "课堂", "授课", "学习", "教育", "直播课"),
        "scene_terms": (
            "电脑上课", "大屏教学", "电脑版下载", "桌面课堂", "Win版下载", "稳定授课",
            "电脑听课", "桌面授课", "Win上课", "大屏课堂",
        ),
        "pain_points": (
            "电脑上课卡顿", "搜不到下载入口", "安装失败", "网课打不开",
            "只要电脑版", "课堂进不去", "旧版卡课", "电脑端登不上",
        ),
        "industry_words": ("教学软件", "网课工具", "电脑课堂", "桌面教学", "授课工具"),
        "forbidden_extra": IMAGE_VIEW_TERMS + ORDER_TERMS + ("远程桌面", "专业剪辑"),
    },
    {
        "id": "file_transfer",
        "label": "文件传输/互传",
        "name_hints": ("互传", "传输", "飞秋", "快传", "AirDroid", "百度网盘", "网盘"),
        "intro_hints": ("传输", "互传", "文件", "跨设备", "手机电脑"),
        "scene_terms": (
            "电脑传文件", "跨设备互传", "电脑版下载", "桌面传输", "Win版下载", "文件快传",
            "电脑网盘", "桌面同步", "Win快传", "大屏传文件",
        ),
        "pain_points": (
            "电脑传文件慢", "搜不到下载入口", "安装失败", "跨设备传文件失败",
            "只要电脑版", "网盘打不开", "旧版传不了", "同步失败",
        ),
        "industry_words": ("文件传输工具", "互传软件", "跨设备传输", "电脑网盘", "快传工具"),
        "forbidden_extra": IMAGE_VIEW_TERMS + ORDER_TERMS + ("远程桌面", "电脑聊天", "专业剪辑"),
    },
    {
        "id": "browser_search",
        "label": "浏览器/搜索",
        "name_hints": ("夸克", "浏览器", "Chrome", "Edge", "QQ浏览器", "火狐", "Firefox", "搜狗浏览器", "世界之窗", "悟空浏览器", "谷歌浏览器", "MicrosoftEdge"),
        "intro_hints": ("搜索", "浏览器", "AI搜索", "网页"),
        "scene_terms": (
            "电脑搜索", "桌面浏览器", "电脑版下载", "Win版下载", "大屏浏览", "PC搜索",
            "Win浏览器", "桌面搜索", "电脑上网", "大屏网页",
        ),
        "pain_points": (
            "搜不到下载入口", "安装失败", "只要电脑版", "浏览器打不开",
            "网页打不开", "旧版太慢", "电脑端登不上", "找不到电脑版",
        ),
        "industry_words": ("浏览器", "搜索工具", "电脑浏览器", "Win浏览器", "桌面浏览器"),
        "forbidden_extra": IMAGE_VIEW_TERMS + ORDER_TERMS + ("远程桌面", "电脑聊天"),
    },
    {
        "id": "reading",
        "label": "阅读/小说",
        "name_hints": ("小说", "阅读", "七猫", "微信读书", "起点"),
        "intro_hints": ("阅读", "小说", "书籍", "章节"),
        "scene_terms": (
            "电脑阅读", "大屏看小说", "电脑版下载", "桌面阅读", "Win版下载", "离线阅读",
            "电脑看书", "桌面看小说", "Win阅读", "大屏阅读",
        ),
        "pain_points": (
            "电脑阅读不便", "搜不到下载入口", "安装失败", "只要电脑版",
            "阅读器打不开", "旧版看不了", "章节加载失败", "找不到电脑版",
        ),
        "industry_words": ("阅读软件", "小说阅读器", "电脑阅读", "桌面阅读", "看书工具"),
        "forbidden_extra": IMAGE_VIEW_TERMS + ORDER_TERMS + ("远程桌面", "专业剪辑"),
    },
    {
        "id": "design",
        "label": "设计/家装",
        "name_hints": ("酷家乐", "设计", "3D", "家装", "装修"),
        "intro_hints": ("设计", "装修", "家装", "效果图", "户型", "渲染"),
        "scene_terms": (
            "电脑设计", "快速出方案", "电脑版下载", "桌面设计", "Win版下载", "效果图渲染",
            "电脑出图", "桌面渲染", "Win设计", "户型设计",
        ),
        "pain_points": (
            "出图太慢", "搜不到下载入口", "安装失败", "设计软件打不开",
            "只要电脑版", "渲染失败", "旧版出不了图", "方案打不开",
        ),
        "industry_words": ("装修设计软件", "家装设计", "室内设计工具", "电脑设计", "效果图工具"),
        "forbidden_extra": ORDER_TERMS + ("远程桌面", "电脑聊天", "高效接单"),
    },
    {
        "id": "game",
        "label": "游戏/娱乐",
        "name_hints": ("游戏", "五子棋", "迷你世界", "平安京", "快游", "WeGame", "Wegame", "QQ游戏", "决战平安京", "巅峰极速", "UbisoftConnect"),
        "intro_hints": ("游戏", "娱乐", "对战", "棋类"),
        "scene_terms": (
            "电脑玩游戏", "大屏畅玩", "电脑版下载", "桌面游戏", "Win版下载", "PC畅玩",
            "电脑对战", "桌面畅玩", "Win游戏", "大屏游戏",
        ),
        "pain_points": (
            "电脑玩游戏卡顿", "搜不到下载入口", "安装失败", "游戏打不开",
            "只要电脑版", "进不去游戏", "旧版闪退", "找不到电脑版",
        ),
        "industry_words": ("电脑游戏", "PC游戏", "桌面游戏", "Win游戏", "对战平台"),
        "forbidden_extra": IMAGE_VIEW_TERMS + ORDER_TERMS + ("远程桌面", "专业剪辑"),
    },
    {
        "id": "map_earth",
        "label": "地图/地球",
        "name_hints": (
            "Google Earth", "google earth", "谷歌地球", "谷歌地图", "高德地图",
            "腾讯地图", "百度地图",
        ),
        "intro_hints": ("卫星", "地球", "街景", "三维", "地图", "地形", "影像"),
        "scene_terms": (
            "卫星地图", "三维地球", "高清街景", "电脑看地球", "电脑版下载", "桌面地图",
            "Win看地图", "全球影像", "三维地形", "大屏看地图",
        ),
        "pain_points": (
            "电脑上看不到卫星图", "搜不到下载入口", "安装失败", "地球软件打不开",
            "只要电脑版", "旧版影像太旧", "街景打不开",
        ),
        "industry_words": ("卫星地图", "三维地球", "地图软件", "地球软件", "电脑地图"),
        "forbidden_extra": IMAGE_VIEW_TERMS + ORDER_TERMS + ("远程桌面", "电脑聊天", "专业剪辑"),
    },
)

_DEFAULT_PROFILE = ProductProfile(
    category="generic",
    label="PC软件",
    scene_terms=(
        "电脑版下载", "Win版下载", "PC端下载", "桌面版安装", "电脑安装包", "稳定下载",
        "电脑客户端", "桌面客户端", "专业版下载", "电脑版安装",
    ),
    pain_points=(
        "搜不到下载入口", "安装到一半失败", "只要电脑版", "旧版功能不全", "软件打不开",
        "找不到电脑版", "安装失败", "闪退打不开",
    ),
    industry_words=("电脑软件", "PC软件", "应用软件", "桌面软件", "Win软件"),
    forbidden_terms=IMAGE_VIEW_TERMS + ORDER_TERMS,
)


def _score_category(product: str, intro: str, cat: dict) -> int:
    score = 0
    p = product or ""
    pl = p.lower()
    for hint in cat.get("name_hints") or ():
        if not hint:
            continue
        hl = hint.lower()
        if hint == p or hl == pl:
            score += 6
        elif len(hint) >= 3 and (hint in p or hl in pl):
            score += 4
        elif len(hint) == 2 and (p.startswith(hint) or pl.startswith(hl)):
            score += 2
    for hint in cat.get("intro_hints") or ():
        if hint in intro or hint.lower() in intro.lower():
            score += 2
    return score


_CROSS_SCENE_LOCK: tuple[tuple[str, tuple[str, ...]], ...] = (
    ("专业看图", ("看图", "CAD", "cad", "图纸", "DWG", "dwg")),
    ("快速出图", ("看图", "CAD", "cad", "图纸", "出图")),
    ("图纸", ("看图", "CAD", "cad", "图纸", "DWG")),
    ("高效接单", ("接单", "商家", "外卖", "店铺")),
    ("远程桌面", ("远程", "控制", "唤醒", "远控")),
    ("电脑聊天", ("聊天", "通讯", "消息", "社交", "即时")),
    ("专业剪辑", ("剪辑", "后期", "视频编辑")),
    ("电脑看片", ("看片", "播放", "影音", "视频", "直播")),
)

_GENERIC_DOWNLOAD_SCENES = (
    "电脑版下载",
    "Win版下载",
    "桌面版安装",
    "PC端下载",
    "电脑安装包",
    "稳定下载",
    "电脑端下载",
    "电脑客户端",
    "桌面客户端",
    "专业版下载",
    "电脑版安装",
    "Win版安装",
    "最新版下载",
    "新版安装包",
    "Win客户端",
)
_GENERIC_MID_ONLY = frozenset(
    {
        "电脑客户端",
        "PC软件",
        "应用软件",
        "电脑软件",
        "桌面软件",
        "Win软件",
        "电脑应用",
        "客户端软件",
        "电脑版",
        "客户端",
    }
)
_TITLE_JUNK_PADS = (
    "稳定新版极速",
    "稳定新版",
    "稳定重装版",
    "下载入口通道",
    "入口通道",
    "安装入口",
)
MAX_LEFT_REUSE = 2
MAX_MID_REUSE = 1
_UNIQUE_MID_BANK = (
    "电脑大屏使用更方便",
    "Win上运行更稳定",
    "大屏操作更清楚",
    "桌面安装一次就好",
    "Win版打开不卡顿",
    "大屏查看更完整",
    "桌面端用着更及时",
    "Win上兼容更稳当",
    "大屏显示更清楚",
    "大屏操作更跟手",
    "桌面长期用着更稳",
    "电脑上操作更完整",
    "大屏使用不费眼",
    "桌面端收发更及时",
    "Win上运行不掉线",
)
_EMPTY_USE_RE = re.compile(
    r"打开就能用|装好就能(?:直接)?用|装好即用|装完即用|即装即用|即下即用|即点即用|"
    r"下载即用|点开即用|打开即用|安装即用|现在就能用|马上就能用|立即用|马上用|"
    r"电脑装好马上能用|Win上装好就能用|桌面打开更顺手|电脑端打开更省心"
)
_INTRO_FEATURE_SCENES: tuple[tuple[tuple[str, ...], tuple[str, ...]], ...] = (
    (("远程", "控制", "唤醒", "远控"), ("远程控制", "电脑远控", "稳定连接")),
    (("聊天", "通讯", "消息", "语音"), ("大屏收消息传文件更方便", "电脑语音视频通话更清晰", "消息同步到桌面更清楚")),
    (("开播", "推流", "直播伴侣"), ("电脑直播", "桌面开播", "游戏直播")),
    (("弹幕", "追番", "新番", "番剧", "动漫", "Up主", "UP主", "ACG"), ("电脑追番", "弹幕看片", "大屏看番", "看UP主")),
    (("看图", "CAD", "图纸", "DWG"), ("电脑看图", "图纸打开", "快速出图")),
    (("输入", "打字", "五笔", "拼音"), ("电脑打字", "Win输入法", "桌面输入")),
    (("传输", "互传", "快传"), ("电脑传文件", "跨设备互传", "文件快传")),
    (("杀毒", "防护", "安全", "病毒"), ("电脑防护", "系统防护", "Win安全")),
    (("驱动", "硬件检测"), ("驱动匹配", "电脑检测", "系统优化")),
    (("剪辑", "后期"), ("电脑剪辑", "桌面剪辑", "Win剪辑")),
    (("短剧", "追剧", "剧场", "连载"), ("电脑大屏追剧更沉浸", "桌面看短剧不伤眼", "缓存离线接着看")),
    (("播放", "影音", "看片"), ("电脑看片", "大屏播放", "桌面影音")),
    (("视频",), ("电脑看片", "大屏播放", "桌面影音")),
    (("接单", "商家", "外卖", "店铺"), ("电脑接单", "大屏看单", "店铺管理")),
    (("教学", "网课", "课堂", "授课"), ("电脑上课", "大屏教学", "桌面课堂")),
    (("浏览器", "搜索", "网页"), ("电脑搜索", "桌面浏览", "Win浏览器")),
    (("阅读", "小说"), ("电脑阅读", "大屏看书", "桌面阅读")),
    (("设计", "装修", "效果图"), ("电脑设计", "桌面设计", "效果图渲染")),
    (("游戏", "对战"), ("电脑畅玩", "大屏游戏", "PC畅玩")),
    (("助理", "办公", "AI", "工作"), ("电脑办公", "桌面助理", "AI办公")),
    (("会议", "协作"), ("电脑开会", "大屏协作", "桌面会议")),
    (("压缩", "解压"), ("电脑压缩", "Win解压", "桌面压缩")),
    (("网盘", "云盘"), ("电脑网盘", "桌面同步", "Win网盘")),
    (("卫星", "地球", "街景", "地形"), ("卫星地图", "三维地球", "高清街景", "电脑看地球")),
)


def _clip_intro(intro: str, max_len: int = 220) -> str:
    text = re.sub(r"\s+", "", (intro or "").strip())
    if len(text) <= max_len:
        return text
    cut = text[:max_len]
    for sep in ("。", "！", "；", ".", "!"):
        i = cut.rfind(sep)
        if i >= 40:
            return cut[: i + 1]
    return cut + "…"


def _hanzi_only(text: str) -> str:
    return "".join(ch for ch in text if "\u4e00" <= ch <= "\u9fff")


_PHRASE_KEEP = (
    "工具", "软件", "助手", "助理", "客户端", "播放器", "浏览器", "输入法",
    "直播", "远程", "控制", "聊天", "通讯", "传输", "互传", "看图", "剪辑",
    "办公", "网盘", "压缩", "杀毒", "驱动", "会议", "设计", "阅读",
)


def _phrases_from_intro(intro: str) -> list[str]:
    out: list[str] = []
    for m in re.finditer(
        r"(?:是一款|推出的|打造的|专为.{0,8}打造的)([^，。；,\n]{2,16})",
        intro or "",
    ):
        chunk = re.sub(r"^(专门为.+?的|一款)", "", m.group(1)).strip("的了哦啊 ，,")
        chunk = _hanzi_only(chunk)
        if 2 <= len(chunk) <= 8 and any(k in chunk for k in _PHRASE_KEEP):
            out.append(chunk)
    return out


def _pc_wrap_scene(term: str) -> str:
    raw = _hanzi_only(term)
    if not raw:
        return ""
    if any(k in raw for k in ("电脑", "桌面", "大屏")) or raw.startswith("Win") or raw.startswith("PC"):
        scene = raw[:6]
    else:
        scene = ("电脑" + raw)[:6]
    n = len(_hanzi_only(scene))
    if n < 2 or n > 6:
        return ""
    return scene


def _derive_terms_from_intro(product: str, intro: str) -> dict[str, tuple[str, ...]]:
    blob = f"{product}{intro}"
    scenes: list[str] = []
    for phrase in _phrases_from_intro(intro):
        scene = _pc_wrap_scene(phrase)
        if scene:
            scenes.append(scene)
    chatty = any(k in blob for k in ("聊天", "通讯", "通话", "会议"))
    for keys, mapped in _INTRO_FEATURE_SCENES:
        if not any(k in blob for k in keys):
            continue
        if keys[0] == "游戏" and "游戏助手" in blob and "玩游戏" not in blob:
            continue
        if keys == ("视频",) and chatty:
            continue
        scenes.extend(mapped)
    for base in ("电脑版下载", "Win版下载", "桌面版安装"):
        scenes.append(base)
    scenes = list(dict.fromkeys(s for s in scenes if s and s not in {product, f"电脑{product}"}))

    pains = [
        "搜不到下载入口",
        "安装到一半失败",
        "只要电脑版",
        "旧版功能不全",
        "软件打不开",
    ]
    for keys, extra in (
        (("聊天", "消息", "通讯"), ("电脑不能聊天", "消息不同步")),
        (("远程", "控制"), ("远程连不上", "电脑远控不稳")),
        (("看图", "图纸", "CAD"), ("图纸打不开", "看图软件找不到")),
        (("直播",), ("电脑开播找不到工具", "直播工具装不上")),
        (("传输", "互传"), ("电脑传文件失败", "跨设备传文件失败")),
        (("输入", "打字"), ("电脑打字不顺", "输入法找不到")),
        (("助理", "办公", "AI"), ("电脑办公缺助手", "工作产物做不快")),
    ):
        if any(k in blob for k in keys):
            pains[0:0] = list(extra)

    industry = []
    for phrase in _phrases_from_intro(intro)[:3]:
        word = _hanzi_only(phrase)[:6] or ""
        if 2 <= len(word) <= 6:
            industry.insert(0, word if word.endswith(("软件", "工具", "助手")) else word + "工具")
    industry = [w for w in dict.fromkeys(industry) if w not in INDUSTRY_FALLBACKS]

    forbidden: list[str] = []
    blob_l = blob.lower()
    for term, keys in _CROSS_SCENE_LOCK:
        if not any(k.lower() in blob_l for k in keys):
            forbidden.append(term)
    forbidden.extend(t for t in ORDER_TERMS if t not in forbidden)
    if "看图" not in blob and "CAD" not in blob and "cad" not in blob_l:
        forbidden.extend(t for t in IMAGE_VIEW_TERMS if t not in forbidden)

    return {
        "scene_terms": tuple(scenes[:16] or _DEFAULT_PROFILE.scene_terms),
        "pain_points": tuple(list(dict.fromkeys(pains))[:10]),
        "industry_words": tuple(industry[:8]),
        "forbidden_terms": tuple(dict.fromkeys(forbidden)),
    }


def infer_product_profile(product: str, detail=None) -> ProductProfile:
    intro = ""
    if detail is not None:
        intro = (getattr(detail, "intro", None) or "") + " " + (
            getattr(detail, "keyword", None) or ""
        )
    best = _DEFAULT_PROFILE
    best_score = 0
    for cat in _CATEGORY_DEFS:
        score = _score_category(product, intro, cat)
        if score > best_score:
            best_score = score
            forbidden = tuple(
                dict.fromkeys(
                    list(cat.get("forbidden_extra") or ())
                    + list(IMAGE_VIEW_TERMS)
                    + list(ORDER_TERMS)
                )
            )
            if cat["id"] == "cad_view":
                forbidden = tuple(
                    t for t in forbidden if t not in IMAGE_VIEW_TERMS
                ) + tuple(
                    t for t in ORDER_TERMS if t not in ("高效接单",)
                )
            best = ProductProfile(
                category=cat["id"],
                label=cat["label"],
                scene_terms=tuple(cat["scene_terms"]),
                pain_points=tuple(cat["pain_points"]),
                industry_words=tuple(cat["industry_words"]),
                forbidden_terms=forbidden,
            )
    mobile_primary = any(
        k in intro for k in ("手机端", "仅支持手机", "安卓版", "iOS版", "苹果手机", "安卓手机")
    )
    pc_note = ""
    if mobile_primary:
        pc_note = (
            "软件介绍偏移动端：仍只写用户在电脑上搜索下载/安装客户端的意图，"
            "场景词围绕电脑获取安装包、大屏使用、稳定运行，禁止编造介绍里没有的功能场景。"
        )
    if intro.strip():
        derived = _derive_terms_from_intro(product, intro)
        scenes = list(derived["scene_terms"])
        if best_score >= 4:
            for s in best.scene_terms:
                if s in scenes:
                    continue
                if "剪辑" in s and "剪辑" not in intro:
                    continue
                scenes.append(s)
        label = best.label if best_score >= 4 else "按软件介绍"
        industry = list(best.industry_words) if best_score >= 4 else []
        industry.extend(derived["industry_words"])
        industry = [w for w in dict.fromkeys(industry) if w and w not in INDUSTRY_FALLBACKS]
        return ProductProfile(
            category=best.category if best_score >= 4 else "from_intro",
            label=label,
            scene_terms=tuple(scenes[:24]) or derived["scene_terms"],
            pain_points=derived["pain_points"],
            industry_words=tuple(industry[:8]) or derived["industry_words"] or best.industry_words,
            forbidden_terms=derived["forbidden_terms"],
            mobile_primary=mobile_primary,
            pc_note=pc_note,
        )
    return ProductProfile(
        category=best.category,
        label=best.label,
        scene_terms=best.scene_terms,
        pain_points=best.pain_points,
        industry_words=best.industry_words,
        forbidden_terms=best.forbidden_terms,
        mobile_primary=mobile_primary,
        pc_note=pc_note,
    )


def rewrite_intro_for_prompt(product: str, detail, profile: ProductProfile) -> str:
    """把 产品详情.xlsx 介绍改写成可直接进提示词的产品要求。"""
    intro = (getattr(detail, "intro", None) or "").strip() if detail else ""
    keyword = (getattr(detail, "keyword", None) or "").strip() if detail else ""
    clean = (getattr(detail, "clean_name", None) or "").strip() if detail else ""
    summary = _clip_intro(intro) if intro else ""
    lines = [
        "# 本产品要求（根据 产品详情.xlsx 软件介绍改写，场景词/痛点必须以此为准）",
        f"当前产品：{product}",
        "推广场景：PC端软件下载/安装（Win/电脑/桌面客户端），不是手机App促销",
    ]
    if clean and clean != product:
        lines.append(f"清洗后产品名：{clean}")
    if keyword:
        lines.append(f"关键词：{keyword}")
    if summary:
        lines.append(f"介绍摘要：{summary}")
        lines.append(
            "改写要点：把上述介绍落到「电脑上下载/安装客户端」；"
            "标题中段行业场景词、描述痛点只能用介绍里有的功能，禁止套用其它软件。"
        )
    else:
        lines.append(
            f"产品详情.xlsx 中未找到「{product}」的介绍，请根据产品名推断 PC 端核心用途后再写场景词。"
        )
    lines.append("提炼出的行业场景词：" + "、".join(profile.scene_terms))
    lines.append("提炼出的痛点方向：" + "、".join(profile.pain_points))
    lines.append(
        "标题优先2段，中段写这个软件在电脑上办成的事，从上面的场景词里来。"
        "默认1组{}。不要用口号凑第二段，不要写入口、通道。"
    )
    lines.append(
        "描述1和描述2是同一段，先写整段再切开，后半接着前半。"
        "能力只从本产品介绍来。不要20条「找不到入口」，不要20条「绿色无广告」。"
    )
    if profile.forbidden_terms:
        lines.append("介绍未涉及、禁止使用：" + "、".join(profile.forbidden_terms[:14]))
    if profile.pc_note:
        lines.append(profile.pc_note)
    return "\n".join(lines) + "\n"


def format_category_guidance(product: str, profile: ProductProfile) -> str:
    return rewrite_intro_for_prompt(product, None, profile)


def _feature_bits(profile: ProductProfile | None, product: str = "") -> list[str]:
    """从介绍提炼出的能力里取两句，跳过下载套话和「打开就能用」。"""
    profile = profile or _DEFAULT_PROFILE
    skip_part = ("下载", "安装", "入口", "通道", "电脑版", "客户端")
    bits: list[str] = []
    for raw in list(profile.scene_terms or ()):
        s = (raw or "").strip()
        if not s or _EMPTY_USE_RE.search(s):
            continue
        if any(k in s for k in skip_part):
            continue
        if s == (product or "").strip():
            continue
        if count_hanzi(s) < 2 or s in bits:
            continue
        bits.append(s)
        if len(bits) >= 2:
            break
    return bits


def _one_line_intro(product: str, profile: ProductProfile | None = None) -> str:
    """把空话换成这个软件做什么的一句介绍。"""
    bits = _feature_bits(profile, product)
    if len(bits) >= 2:
        return f"支持{bits[0]}，{bits[1]}"
    if bits:
        return f"支持{bits[0]}"
    name = (product or "").strip() or "该软件"
    return f"支持{name}在电脑上的主要功能"


def _intro_variants(profile: ProductProfile | None, product: str = "") -> list[str]:
    intro = _one_line_intro(product, profile)
    bits = _feature_bits(profile, product)
    out = [intro]
    for bit in bits:
        line = f"支持{bit}"
        if line not in out:
            out.append(line)
    return out


def _swap_empty_use(text: str, intro: str) -> str:
    """空话子句改成介绍，其余分句保留。"""
    if not text or not _EMPTY_USE_RE.search(text):
        return text
    parts = re.split(r"([，,])", text)
    out: list[str] = []
    used = False
    i = 0
    while i < len(parts):
        chunk = parts[i]
        sep = parts[i + 1] if i + 1 < len(parts) else ""
        if _EMPTY_USE_RE.search(chunk):
            if not used:
                chunk = intro
                used = True
            else:
                chunk = ""
                sep = ""
        if chunk:
            out.append(chunk)
            if sep:
                out.append(sep)
        i += 2
    merged = "".join(out)
    merged = re.sub(r"[，,]{2,}", "，", merged).strip("，, ")
    return merged or intro


def _content_scenes(profile: ProductProfile | None, exclude: set[str] | None = None) -> list[str]:
    profile = profile or _DEFAULT_PROFILE
    skip = set(exclude or ()) | set(INDUSTRY_FALLBACKS) | set(_GENERIC_DOWNLOAD_SCENES) | set(_GENERIC_MID_ONLY) | set(_CTA_ONLY_MIDS)
    out: list[str] = []
    for s in list(profile.scene_terms):
        s = (s or "").strip()
        if not s or s in skip or s in out or _EMPTY_USE_RE.search(s):
            continue
        out.append(s)
    if not out:
        out = _intro_variants(profile, "") or [
            s for s in _UNIQUE_MID_BANK if not _EMPTY_USE_RE.search(s)
        ]
    if len(out) < 20:
        for s in _intro_variants(profile, "") + [
            x for x in _UNIQUE_MID_BANK if not _EMPTY_USE_RE.search(x)
        ]:
            if s in skip or s in out or _EMPTY_USE_RE.search(s):
                continue
            out.append(s)
            if len(out) >= 24:
                break
    return out


def _scene_extra_for_product(product: str, seq: int, profile: ProductProfile | None = None) -> str:
    profile = profile or infer_product_profile(product)
    extras = _content_scenes(profile)
    if not extras:
        extras = _intro_variants(profile, product) or ["支持电脑端主要功能"]
    extra = extras[(max(seq, 1) - 1) % len(extras)]
    if any(t in extra for t in profile.forbidden_terms):
        extra = extras[0]
    if not _is_cad_like_product(product) and any(t in extra for t in IMAGE_VIEW_TERMS):
        extra = extras[0]
    if not _is_merchant_like_product(product) and any(t in extra for t in ORDER_TERMS):
        extra = extras[0]
    return extra


def _industry_fallback_word(seq: int, profile: ProductProfile | None = None) -> str:
    profile = profile or _DEFAULT_PROFILE
    words = [w for w in profile.industry_words if w and w not in INDUSTRY_FALLBACKS]
    if not words:
        words = list(profile.industry_words) or ["电脑软件"]
    return words[(max(seq, 1) - 1) % len(words)]


def _normalize_title_separators(title: str, sep: str = "-") -> str:
    """把 | 等非法分隔符统一为 -/_，便于本地修复旧 CSV。"""
    if not title:
        return title
    out: list[str] = []
    depth = 0
    for ch in title:
        if ch == "{":
            depth += 1
            out.append(ch)
        elif ch == "}":
            depth = max(0, depth - 1)
            out.append(ch)
        elif depth == 0 and ch == "|":
            out.append(sep)
        else:
            out.append(ch)
    return "".join(out)


def _strip_forbidden_terms(text: str, profile: ProductProfile) -> str:
    out = text or ""
    for term in profile.forbidden_terms:
        if term and term in out:
            out = out.replace(term, "")
    if profile.category != "cad_view":
        for term in IMAGE_VIEW_TERMS:
            if term in out:
                out = out.replace(term, "")
    return out


@dataclass
class PitchRules:
    """从 pitch.txt 解析出的可执行规则；解析不到的字段为 None/空，对应校验自动跳过。"""

    count: int | None = None
    title_min: int | None = None
    title_max: int | None = None
    desc1_min: int | None = None
    desc1_max: int | None = None
    desc2_min: int | None = None
    desc2_max: int | None = None
    title_require_brace: bool = False
    desc1_require_brace: bool = False
    desc2_forbid_brace: bool = False
    title_must_any: list[str] = field(default_factory=list)
    desc_must_any: list[str] = field(default_factory=list)
    title_need_trigger: bool = False
    desc2_need_digit: bool = False
    desc2_need_cta: bool = False
    forbid_promo: bool = False
    title_need_sep: bool = False
    title_seps: tuple[str, ...] = DEFAULT_TITLE_SEPS
    desc2_need_diff: bool = False
    title_need_year: bool = False
    title_need_pc: bool = False
    forbid_vague: bool = False
    desc2_need_term: bool = False
    desc1_must_dl: bool = False
    forbid_bare_product: bool = False
    forbid_mobile_promo: bool = False
    industry_fallback: int = 0
    intent_types: list[str] = field(default_factory=list)
    title_clause: str = ""
    desc1_clause: str = ""
    desc2_clause: str = ""
    example_title: str = ""
    example_desc1: str = ""
    example_desc2: str = ""
    title_brace_max: int = 1
    title_left_allow_brace: bool = False

    def summary_lines(self) -> list[str]:
        lines = []
        if self.count:
            lines.append(f"每产品条数: {self.count}")
        if self.title_min is not None or self.title_max is not None:
            lines.append(
                f"标题1汉字: {self.title_min or '?'}~{self.title_max or '?'}"
                + ("；需{}" if self.title_require_brace else "")
            )
        if self.desc1_min is not None or self.desc1_max is not None:
            lines.append(
                f"描述1汉字: {self.desc1_min or '?'}~{self.desc1_max or '?'}"
                + ("；需{}" if self.desc1_require_brace else "")
            )
        if self.desc2_min is not None or self.desc2_max is not None:
            lines.append(
                f"描述2汉字: {self.desc2_min or '?'}~{self.desc2_max or '?'}"
                + ("；禁止{}" if self.desc2_forbid_brace else "")
            )
        if self.title_must_any:
            lines.append("标题必含其一: " + "/".join(self.title_must_any))
        if self.desc_must_any:
            lines.append("描述必含其一: " + "/".join(self.desc_must_any))
        if self.title_need_trigger:
            lines.append("标题前8字须含数字或一键/新版/下载")
        if self.desc2_need_digit:
            lines.append("描述2须含数字")
        if self.desc2_need_cta:
            lines.append("描述2须含行动号召")
        if self.forbid_promo:
            lines.append("禁止优惠/领券/立减等促销话术")
        lines.append(
            "标题分段：1～3段均可，优先2段卖点；分隔符只用 - 或 _"
            + (f"；风格参考 {self.example_title}" if self.example_title else "")
            + f"；标题最多{self.title_brace_max}组{{}}"
        )
        if self.desc2_need_diff:
            lines.append("描述2须含具体能力或差异（支持/纯净/兼容Win等）")
        if self.forbid_vague:
            lines.append("禁止空泛夸「好用」「强大」")
        if self.desc2_need_term:
            lines.append("描述2须含行业词，且不能用{}、不裸写产品名")
        if self.desc1_must_dl:
            lines.append("描述1须含「下载」或「安装」")
        if self.forbid_bare_product:
            lines.append("产品名只出现在{}内，标题第一段与描述2禁止裸写")
        if self.forbid_mobile_promo:
            lines.append("禁止手机版/安卓/苹果/在线网页等非PC推广表述")
        if self.industry_fallback:
            lines.append(f"其中 {self.industry_fallback} 条标题用通用行业词兜底")
        if self.intent_types:
            lines.append("意图覆盖: " + "、".join(self.intent_types) + "；每类至少2条")
        return lines


def read_text(path: Path) -> str:
    raw = path.read_bytes()
    if not raw:
        raise ValueError(f"文件为空（请先保存）：{path}")
    for encoding in ("utf-8-sig", "utf-8", "gb18030"):
        try:
            return raw.decode(encoding)
        except UnicodeDecodeError:
            continue
    raise ValueError(f"无法识别文件编码：{path}")


def _product_key(name: str) -> str:
    """与上线脚本一致：AndroidStudio 与 Android Studio 相同。"""
    try:
        if str(PROJECT_ROOT) not in sys.path:
            sys.path.insert(0, str(PROJECT_ROOT))
        from data_loader import product_key  # noqa: WPS433

        return product_key(name)
    except Exception:
        return re.sub(r"[\s\-_/]+", "", name or "").lower()


def load_products(
    path: Path,
    status_filter: str | None = "启用",
    max_upload_count: int | None = None,
) -> list[str]:
    """默认读项目 产品名.xlsx，按状态筛选；--products 仍可指定其它 xlsx/txt。"""
    if path.suffix.lower() in {".xlsx", ".xlsm"}:
        if str(PROJECT_ROOT) not in sys.path:
            sys.path.insert(0, str(PROJECT_ROOT))
        from data_loader import load_product_list  # noqa: WPS433

        products = load_product_list(
            path,
            status_filter=status_filter,
            max_upload_count=max_upload_count,
        )
    else:
        text = read_text(path)
        products = [line.strip() for line in text.splitlines() if line.strip()]
    seen: set[str] = set()
    unique: list[str] = []
    for name in products:
        if not name:
            continue
        key = _product_key(name)
        if key in seen:
            continue
        seen.add(key)
        unique.append(name)
    if not unique:
        hint = ""
        if status_filter and path.suffix.lower() in {".xlsx", ".xlsm"}:
            all_names = load_product_list(path, status_filter=None)
            hint = (
                f"\n当前筛选状态「{status_filter}」，没有匹配产品；"
                f"表中共 {len(all_names)} 个产品（可能已禁用或不符合轮次筛选）。\n"
                "可改用：\n"
                "  --status all                 按全部产品重新生成\n"
                "  --product 产品名             只重写指定产品（不限状态）\n"
                "  或启用目标产品，并确认上线次数符合筛选条件"
            )
        raise ValueError(f"产品列表为空：{path}{hint}")
    return unique


def load_existing_products(csv_path: Path) -> set[str]:
    """已有标题的产品名（去空格后的 key）。空行不算已生成。"""
    if not csv_path.exists() or csv_path.stat().st_size == 0:
        return set()
    names: set[str] = set()
    with csv_path.open(encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f)
        for row in reader:
            name = (row.get("产品") or row.get("产品名") or "").strip()
            title = (row.get("标题1") or row.get("标题") or "").strip()
            if name and title:
                names.add(_product_key(name))
    return names


def load_product_row_counts(csv_path: Path) -> dict[str, int]:
    """每个产品 key 在 CSV 中的创意条数。"""
    counts: dict[str, int] = {}
    if not csv_path.exists() or csv_path.stat().st_size == 0:
        return counts
    with csv_path.open(encoding="utf-8-sig", newline="") as f:
        for row in csv.DictReader(f):
            name = (row.get("产品") or row.get("产品名") or "").strip()
            title = (row.get("标题1") or row.get("标题") or "").strip()
            if name and title:
                key = _product_key(name)
                counts[key] = counts.get(key, 0) + 1
    return counts


def remove_products_from_csv(csv_path: Path, keys: set[str]) -> int:
    """从 CSV 删除指定产品 key 的所有行，返回删除行数。"""
    if not keys or not csv_path.exists() or csv_path.stat().st_size == 0:
        return 0
    rows: list[dict] = []
    removed = 0
    with csv_path.open(encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f)
        raw_fields = list(reader.fieldnames or CSV_FIELDS)
        fieldnames = [fn for fn in raw_fields if fn]
        if not fieldnames:
            fieldnames = list(CSV_FIELDS)
        for row in reader:
            name = (row.get("产品") or row.get("产品名") or "").strip()
            if name and _product_key(name) in keys:
                removed += 1
                continue
            rows.append({fn: (row.get(fn) or "") for fn in fieldnames})
    with csv_path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(
            f, fieldnames=fieldnames, extrasaction="ignore", lineterminator="\n"
        )
        writer.writeheader()
        writer.writerows(rows)
    return removed


def csv_has_data(csv_path: Path) -> bool:
    return bool(load_existing_products(csv_path))


def load_pitch(path: Path) -> str:
    text = read_text(path).strip()
    if "<>" not in text:
        raise ValueError(f"话术模板中未找到占位符 <> ：{path}")
    return text


def load_blocklist(path: Path) -> list[str]:
    if not path.exists() or path.stat().st_size == 0:
        return []
    words = [line.strip() for line in read_text(path).splitlines() if line.strip()]
    return sorted(set(words), key=len, reverse=True)


def fill_pitch(pitch: str, product: str) -> str:
    # 全文替换，兼容 pitch 中多处 <>
    return pitch.replace("<>", product)


def load_product_details_index(path: Path | None = None) -> tuple[dict, int]:
    """加载 产品详情.xlsx；失败时返回空索引。"""
    path = Path(path or DEFAULT_PRODUCT_DETAILS)
    try:
        if str(PROJECT_ROOT) not in sys.path:
            sys.path.insert(0, str(PROJECT_ROOT))
        from data_loader import load_product_details  # noqa: WPS433

        return load_product_details(path)
    except Exception as exc:
        print(f"警告：读取产品详情失败（{path}）：{exc}", file=sys.stderr)
        return {}, 0


def lookup_product_detail(index: dict, product: str):
    if not index:
        return None
    try:
        if str(PROJECT_ROOT) not in sys.path:
            sys.path.insert(0, str(PROJECT_ROOT))
        from data_loader import lookup_product_detail as _lookup  # noqa: WPS433

        return _lookup(index, product)
    except Exception:
        return None


def format_product_context(product: str, detail) -> str:
    profile = infer_product_profile(product, detail)
    return rewrite_intro_for_prompt(product, detail, profile)


def _field_clause(pitch: str, name: str) -> str:
    m = re.search(rf"{re.escape(name)}（([^）]+)）", pitch)
    return m.group(1).strip() if m else ""


def _parse_max_hanzi(clause: str) -> int | None:
    m = re.search(r"不超过\s*(\d+)\s*(?:个)?汉字", clause)
    return int(m.group(1)) if m else None


def _parse_min_hanzi(clause: str) -> int | None:
    m = re.search(r"不少于\s*(\d+)\s*(?:个)?汉字", clause)
    return int(m.group(1)) if m else None


def _clause_require_brace(clause: str) -> bool:
    if "不能用{}" in clause or "不可用{}" in clause or "不要用{}" in clause:
        return False
    return "用{}" in clause or "{}圈" in clause


def _clause_forbid_brace(clause: str) -> bool:
    return "不能用{}" in clause or "不可用{}" in clause or "不要用{}" in clause


def _extract_quotes(text: str) -> list[str]:
    return re.findall(r"「([^」]+)」", text)


def _parse_title_seps(pitch: str) -> tuple[str, ...]:
    m = re.search(r"必须用\s*(.+?)其中一种符号分隔", pitch)
    if m:
        seps = re.findall(r'"([-_])"', m.group(1))
        if seps:
            return tuple(dict.fromkeys(seps))
    return DEFAULT_TITLE_SEPS


def parse_pitch_rules(pitch: str) -> PitchRules:
    """从 pitch 文本解析条数、字数、{}规则、必含关键词等。"""
    rules = PitchRules()

    m = re.search(r"撰写\s*(\d+)\s*条", pitch)
    if m:
        rules.count = int(m.group(1))

    rules.title_clause = _field_clause(pitch, "标题1")
    rules.desc1_clause = _field_clause(pitch, "描述1")
    rules.desc2_clause = _field_clause(pitch, "描述2")

    if rules.title_clause:
        rules.title_min = _parse_min_hanzi(rules.title_clause)
        rules.title_max = _parse_max_hanzi(rules.title_clause)
        rules.title_require_brace = _clause_require_brace(rules.title_clause)

    if rules.desc1_clause:
        rules.desc1_min = _parse_min_hanzi(rules.desc1_clause)
        rules.desc1_max = _parse_max_hanzi(rules.desc1_clause)
        rules.desc1_require_brace = _clause_require_brace(rules.desc1_clause)

    if rules.desc2_clause:
        rules.desc2_min = _parse_min_hanzi(rules.desc2_clause)
        rules.desc2_max = _parse_max_hanzi(rules.desc2_clause)
        rules.desc2_forbid_brace = _clause_forbid_brace(rules.desc2_clause)

    # 从分句中提取「关键词」必含规则，随 pitch 文案变化而变化
    for sent in re.split(r"[。！？；\n]", pitch):
        quotes = list(dict.fromkeys(_extract_quotes(sent)))
        if not quotes:
            continue
        if "标题" in sent and ("必须出现" in sent or ("必须" in sent and "出现" in sent)):
            rules.title_must_any = quotes
        if "描述" in sent and (
            "再次出现" in sent or "也需" in sent or "必须出现" in sent or "也必须" in sent
        ):
            rules.desc_must_any = quotes

    if "情感触发词" in pitch or "前8个汉字" in pitch:
        rules.title_need_trigger = True
    if "效果数字" in pitch or "数字效果" in pitch or "利用数字突出" in (rules.desc2_clause or ""):
        rules.desc2_need_digit = True
    if "行动号召" in pitch or "行动号召" in (rules.desc2_clause or ""):
        rules.desc2_need_cta = True
    if any(k in pitch for k in ("领券", "立减", "促销话术", "禁止写成促销")):
        rules.forbid_promo = True
    if any(k in pitch for k in ("两处分隔", "一种分隔符", "只能用一种分隔符")):
        rules.title_need_sep = True
    rules.title_seps = _parse_title_seps(pitch)
    if any(k in pitch for k in ("差异化", "差异要轮换", "必须含具体差异")):
        rules.desc2_need_diff = True
    # [年份可选] 不强制；只有单独的 [年份] 才强制
    if re.search(r"\[年份\](?!可选)", pitch):
        rules.title_need_year = True
    if "标题须含电脑版下载" in pitch or "标题必须含电脑版下载" in pitch:
        rules.title_need_pc = True
    if "好用" in pitch and "强大" in pitch:
        rules.forbid_vague = True
    if "不能用{}" in (rules.desc2_clause or "") and (
        "产品词" in (rules.desc2_clause or "") or "行业词" in (rules.desc2_clause or "")
    ):
        rules.desc2_need_term = True
    if re.search(r"描述1须含.*下载.*安装", pitch):
        rules.desc1_must_dl = True
    if "产品名只出现在{}" in pitch or "知名品牌不能出现产品名" in pitch:
        rules.forbid_bare_product = True
    if "禁止把推广引向手机端" in pitch or "在线网页" in pitch:
        rules.forbid_mobile_promo = True
    m = re.search(r"必须有\s*(\d+)\s*条.*?行业词", pitch)
    if m:
        rules.industry_fallback = int(m.group(1))
    m = re.search(r"覆盖不同意向强弱：([^；\n]+)", pitch)
    if m:
        rules.intent_types = [
            p.strip() for p in re.split(r"[、,，]", m.group(1)) if p.strip()
        ]

    m = re.search(r"正例标题1[：:](.+)", pitch)
    if m:
        rules.example_title = m.group(1).strip()
    m = re.search(r"正例描述1[：:](.+)", pitch)
    if m:
        rules.example_desc1 = m.group(1).strip()
    m = re.search(r"正例描述2[：:](.+)", pitch)
    if m:
        rules.example_desc2 = m.group(1).strip()
    if rules.example_title:
        sample = rules.example_title.replace("<>", "样例产品")
        n_braces = len(braced_terms(sample))
        if n_braces:
            rules.title_brace_max = n_braces
        split = _split_title_parts(sample, rules.title_seps or DEFAULT_TITLE_SEPS)
        if split and split[1]:
            rules.title_left_allow_brace = bool(braced_terms(split[1][0]))
    if any(
        k in pitch
        for k in ("最多1组{}", "整条最多1组{}", "只要1组{}", "不要硬凑两层", "默认只要1组{}")
    ):
        rules.title_brace_max = 1
    if any(
        k in pitch
        for k in ("出现时用{}圈", "产品名或行业词出现时用{}", "第一段可以把产品名")
    ):
        rules.title_left_allow_brace = True

    return rules


def build_output_schema(rules: PitchRules) -> str:
    count_hint = f"{rules.count} 条" if rules.count else "按上方任务要求条数"
    title_bits = []
    if rules.title_min is not None:
        title_bits.append(f"不少于{rules.title_min}汉字")
    if rules.title_max is not None:
        title_bits.append(f"不超过{rules.title_max}汉字")
    if rules.title_require_brace:
        title_bits.append("必须用{}圈起产品名或行业词")
        title_bits.append(f"整条最多{max(1, rules.title_brace_max or 1)}组{{}}，不要硬凑两组")
    if rules.title_must_any:
        title_bits.append("必须含「" + "」或「".join(rules.title_must_any) + "」")
    if rules.title_need_trigger:
        title_bits.append("左侧前8字须含数字或「一键」或「新版」或「下载」")
    title_bits.append("可用1段、2段或3段，优先2段「{品类}下载-具体能力」；分隔符只用 - 或 _，不要混用")
    if rules.forbid_promo:
        title_bits.append("禁止优惠/领券/立减/折扣/限时/秒杀")
    if rules.example_title:
        title_bits.append(f"风格参考（不要20条照抄骨架）：{rules.example_title}")
    if rules.title_clause:
        title_bits.append(f"原文要求：{rules.title_clause}")

    desc1_bits = []
    if rules.desc1_min is not None:
        desc1_bits.append(f"不少于{rules.desc1_min}汉字")
    if rules.desc1_max is not None:
        desc1_bits.append(f"不超过{rules.desc1_max}汉字")
    if rules.desc1_require_brace:
        desc1_bits.append("需用{}圈起行业词")
    if rules.example_desc1:
        desc1_bits.append(f"仿照正例：{rules.example_desc1}")
    if rules.desc1_clause:
        desc1_bits.append(f"原文要求：{rules.desc1_clause}")

    desc2_bits = []
    if rules.desc2_min is not None:
        desc2_bits.append(f"不少于{rules.desc2_min}汉字")
    if rules.desc2_max is not None:
        desc2_bits.append(f"不超过{rules.desc2_max}汉字")
    if rules.desc2_forbid_brace:
        desc2_bits.append("禁止使用{}")
    if rules.desc2_need_digit:
        desc2_bits.append("必须含数字效果")
    if rules.desc2_need_cta:
        desc2_bits.append("必须含「立即」或「马上」或「现在」或「立刻」")
    if rules.desc2_need_diff:
        desc2_bits.append("必须含具体能力或差异（支持全格式/纯净无弹窗/兼容Win等，禁止20条绿色无广告）")
    if rules.desc_must_any:
        desc2_bits.append(
            "描述1或描述2需含「" + "」或「".join(rules.desc_must_any) + "」"
        )
    if rules.example_desc2:
        desc2_bits.append(f"仿照正例：{rules.example_desc2}")
    if rules.desc2_clause:
        desc2_bits.append(f"原文要求：{rules.desc2_clause}")

    return f"""
# 输出格式（必须严格遵守）
请仅输出一个 JSON 数组，不要输出任何其他说明文字、Markdown 代码块或注释。
数组长度：{count_hint}。每个元素结构如下：
{{
  "intent_type": "创意意图类型，2-8个汉字，按该条文案推荐",
  "title1": "{'；'.join(title_bits) or '按上方话术标题1要求'}",
  "desc1": "{'；'.join(desc1_bits) or '按上方话术描述1要求'}",
  "desc2": "{'；'.join(desc2_bits) or '按上方话术描述2要求'}"
}}
补充：
1. 严格遵守上方 pitch 话术。正例是风格参考，不是填空模板；去掉{{}}后必须仍是通顺中文。
2. 字数仅统计汉字；{{}}内文字计入汉字，花括号本身不计入。
3. 标题1默认1组{{}}，不要硬凑两组；描述2禁止{{}}。
4. 20条须覆盖意图：直接下载、找不到入口、要新版本、只要电脑版、安装失败、打不开；每类至少2条，禁止20条同一套话术换词。
5. 投放后台硬限制（必须满足，按去空白后字符数计）：标题1≤{PLATFORM_TITLE_MAX}；描述1+描述2合计≤{PLATFORM_DESC_COMBINED_MAX}。
6. 标题可用1/2/3段，优先2段。中段写这个软件在电脑上办成的事，必须来自上方软件介绍，禁止套用其它产品。
   分隔符只能用 - 或 _。
   标题汉字{rules.title_min or 18}~{rules.title_max or 22}（总长≤{PLATFORM_TITLE_MAX}）。
   禁止用口号凑第二段，禁止中段只剩{{PC软件}}。
7. 描述1和描述2是同一段，先写整段再切开。描述1、描述2各自不少于{rules.desc1_min or 20}个汉字、不超过{rules.desc1_max or 36}个汉字。拼回去必须是一句书面短句，不要口语（禁止想、要在、就装、这款软件、随时、就能）。描述1末尾用逗号。后半接着前半，禁止另起一个卖点。不够字数就补这个软件的具体能力，不要用空话凑。
   开头在定义、收益、场景里轮换。不要20条「找不到入口就装」，不要20条「绿色无广告」。
8. 其中3条标题用通用行业词当主角；其余自然融入核心关键词。
9. 20条标题全文不得重复（去掉分隔符和尾部立即下载后也不得相同）；同一第一段钩子最多2次；中段每条都要不同；「极速」全组最多3条；禁止「入口/通道」；描述整段禁止互相照抄换词。
10. 标题去空白≤30字符。长英文名只圈介绍里的中文行业词。禁止残缺{{}}、空段。
产品名只出现在{{}}内，禁止在第一段裸写品牌名。
"""


def build_prompt(
    filled_pitch: str,
    blocklist: list[str],
    rules: PitchRules,
    product_context: str = "",
) -> str:
    banned = "、".join(blocklist) if blocklist else "（无）"
    ban_rule = (
        f"\n# 违禁词补充（来自 blocklist 文件，与话术要求一并执行）\n"
        f"标题和描述中绝对禁止出现：{banned}。\n"
        f"如需表达领先/权威，可改用「6亿用户的选择」「热门之选」「专业级」等合规说法。\n"
    )
    head = (product_context.rstrip() + "\n\n") if product_context else ""
    return head + filled_pitch.rstrip() + ban_rule + build_output_schema(rules)


def find_banned_words(text: str, blocklist: list[str]) -> list[str]:
    hits: list[str] = []
    lower = text.lower()
    for word in blocklist:
        if not word:
            continue
        if word.isascii():
            if word.lower() in lower:
                hits.append(word)
        elif word in text:
            hits.append(word)
    return hits


def apply_local_replacements(text: str) -> str:
    for src in sorted(BANNED_REPLACEMENTS, key=len, reverse=True):
        dst = BANNED_REPLACEMENTS[src]
        if src.isascii():
            text = re.sub(re.escape(src), dst, text, flags=re.IGNORECASE)
        else:
            text = text.replace(src, dst)
    return text


def count_hanzi(text: str) -> int:
    return len(HANZI_RE.findall(text))


def platform_len(text: str) -> int:
    """与投放清洗逻辑一致：去掉特殊符号与空白后的字符长度。"""
    text = SPECIAL_CHARS_RE.sub("", text or "")
    text = re.sub(r"\s+", "", text)
    return len(text)


def _braces_ok(text: str) -> bool:
    depth = 0
    for ch in text or "":
        if ch == "{":
            depth += 1
        elif ch == "}":
            if depth == 0:
                return False
            depth -= 1
    return depth == 0


def _name_contains_banned(name: str) -> bool:
    text = name or ""
    if not text:
        return False
    lower = text.lower()
    for stem in BANNED_REPLACEMENTS:
        if not stem:
            continue
        if stem.isascii():
            if stem.lower() in lower:
                return True
        elif stem in text:
            return True
    return False


def _needs_compact_title(product: str) -> bool:
    """英文长名套两层 {} 会超过标题 30 字符，必须改成中文行业词卡片。"""
    return platform_len(product or "") >= 8 or _name_contains_banned(product)


def _short_industry_name(profile: ProductProfile | None, seq: int = 1) -> str:
    profile = profile or _DEFAULT_PROFILE
    generic = set(INDUSTRY_FALLBACKS)
    named: list[str] = []
    fallback: list[str] = []
    for w in list(profile.industry_words) + list(profile.scene_terms):
        w = (w or "").strip()
        n = count_hanzi(w)
        if n < 2 or n > 6:
            continue
        if any(ch.isascii() and ch.isalpha() for ch in w):
            continue
        (fallback if w in generic else named).append(w)
    pool = named or fallback or ["电脑软件"]
    return pool[(max(seq, 1) - 1) % len(pool)]


def _force_compact_title(
    product: str,
    rules: PitchRules | None,
    profile: ProductProfile | None,
    seq: int = 1,
    avoid_fps: set[str] | None = None,
    avoid_lefts: dict[str, int] | None = None,
    avoid_mids: dict[str, int] | None = None,
    max_left: int = 2,
    max_mid: int = 1,
) -> str:
    """通顺兜底：1 组 {}、2 段卖点；可避开已用标题/钩子/中段。"""
    profile = profile or infer_product_profile(product)
    seps = (rules.title_seps if rules and rules.title_seps else DEFAULT_TITLE_SEPS)
    min_n = rules.title_min if rules and rules.title_min is not None else 18
    max_n = rules.title_max if rules and rules.title_max is not None else 22
    use_product = bool(product) and not _needs_compact_title(product)
    names: list[str] = []
    if use_product:
        names.append(product)
    names.extend(list(profile.industry_words or ()))
    names.append(_short_industry_name(profile, seq))
    names = [n for n in dict.fromkeys(names) if n and not _name_contains_banned(n)]
    if not names:
        names = ["电脑软件"]
    pool = _content_scenes(profile, exclude=set(names))
    if not pool:
        pool = _content_scenes(profile)
    pool = [s for s in pool if s not in _CTA_ONLY_MIDS] or list(_UNIQUE_MID_BANK)

    def compose(h: str, sc: str, sep: str, three: bool = False) -> str:
        if three:
            return f"{h}{sep}{sc}{sep}立即下载"
        return f"{h}{sep}{sc}"

    def ok(text: str, *, require_formula: bool = True) -> bool:
        if not text or not _braces_ok(text):
            return False
        if platform_len(text) > PLATFORM_TITLE_MAX:
            return False
        if count_hanzi(text) > max_n:
            return False
        if count_hanzi(text) < min_n:
            return False
        if require_formula and _title_formula_issues(text, product, rules):
            return False
        return not _title_collides(
            text,
            avoid_fps or set(),
            avoid_lefts or {},
            avoid_mids or {},
            max_left=max_left,
            max_mid=max_mid,
        )

    hook_makers = (
        lambda n: f"{{{n}}}电脑版下载",
        lambda n: f"{{{n}}}新版下载",
        lambda n: f"2026新版{{{n}}}下载",
        lambda n: f"{{{n}}}下载",
        lambda n: f"{{{n}}}一键下载",
        lambda n: f"{{{n}}}正版下载",
    )
    rotated_scenes = pool[seq - 1 :] + pool[: seq - 1] if pool else pool
    rotated_names = names[seq - 1 :] + names[: seq - 1]
    for require_formula in (True, False):
        for scene in rotated_scenes:
            for ni, name in enumerate(rotated_names):
                for hi, maker in enumerate(hook_makers):
                    sep = seps[(seq - 1 + ni + hi) % len(seps)]
                    hook = maker(name)
                    for three in (False, True):
                        title = compose(hook, scene, sep, three=three)
                        if count_hanzi(title) < min_n and not three:
                            title = compose(f"{{{name}}}电脑版下载", scene, sep, three=False)
                        if ok(title, require_formula=require_formula):
                            return title
    return compose(f"{{{names[0]}}}电脑版下载", pool[0], seps[0], three=True)


def clip_by_platform_len(text: str, max_len: int) -> str:
    """按投放字符上限截断。绝不留下残缺 {}。"""
    if platform_len(text) <= max_len:
        return text
    braces = list(BRACE_TERM_RE.finditer(text))
    if not braces:
        out = []
        for ch in text:
            out.append(ch)
            if platform_len("".join(out)) > max_len:
                out.pop()
                break
        return "".join(out).rstrip("，。！？；、 ,.!?")

    keep = braces[0]
    head = text[: keep.start()]
    mid = keep.group(0)
    tail = text[keep.end() :]
    while platform_len(head + mid + tail) > max_len and tail:
        tail = tail[:-1]
        if tail.endswith("{"):
            tail = tail[:-1]
            break
    while platform_len(head + mid + tail) > max_len and head:
        head = head[:-1]
    result = f"{head}{mid}{tail}"
    if not _braces_ok(result) or platform_len(result) > max_len:
        result = re.sub(r"\{[^{}]*$", "", result).rstrip("-_ ")
    return result.rstrip("，。！？；、 ,.!?")


def enforce_platform_limits(
    title1: str,
    desc1: str,
    desc2: str,
    *,
    product: str = "",
    rules: PitchRules | None = None,
    profile: ProductProfile | None = None,
    seq: int = 1,
) -> tuple[str, str, str]:
    """本地收敛到投放后台标题≤30、描述合计≤80。标题超长或括号残缺时重拼，不截断。"""
    if (
        product
        and rules
        and (
            platform_len(title1) > PLATFORM_TITLE_MAX
            or not _braces_ok(title1)
            or not _split_title_parts(title1, rules.title_seps or DEFAULT_TITLE_SEPS)
        )
    ):
        title1 = _force_compact_title(product, rules, profile, seq)
    elif platform_len(title1) > PLATFORM_TITLE_MAX:
        title1 = clip_by_platform_len(title1, PLATFORM_TITLE_MAX)
        if not _braces_ok(title1):
            title1 = re.sub(r"\{[^{}]*$", "", title1).rstrip("-_ ")
    while platform_len(desc1 + desc2) > PLATFORM_DESC_COMBINED_MAX and desc2:
        desc2 = clip_by_platform_len(desc2, max(0, platform_len(desc2) - 1))
        if not desc2:
            break
    while platform_len(desc1 + desc2) > PLATFORM_DESC_COMBINED_MAX and desc1:
        desc1 = clip_by_platform_len(desc1, max(1, platform_len(desc1) - 1))
        if not _braces_ok(desc1):
            desc1 = re.sub(r"\{[^{}]*$", "", desc1).rstrip("，。,. ")
    return title1, desc1, desc2


def braced_terms(text: str) -> list[str]:
    return [m.strip() for m in BRACE_TERM_RE.findall(text) if m.strip()]


def keep_first_brace(text: str) -> str:
    return keep_n_braces(text, 1)


def keep_n_braces(text: str, n: int) -> str:
    matches = list(BRACE_TERM_RE.finditer(text or ""))
    if n <= 0:
        return unwrap_all_braces(text or "")
    if len(matches) <= n:
        return text or ""
    parts: list[str] = []
    last = 0
    for i, m in enumerate(matches):
        parts.append(text[last : m.start()])
        parts.append(m.group(0) if i < n else m.group(1))
        last = m.end()
    parts.append(text[last:])
    return "".join(parts)


def unwrap_all_braces(text: str) -> str:
    return BRACE_TERM_RE.sub(r"\1", text)


def normalize_brace_quota(
    title1: str, desc1: str, desc2: str, rules: PitchRules
) -> tuple[str, str, str]:
    """按 pitch 正例解析出的 {} 组数做本地收敛，不把正例里的第二组{{}}删掉。"""
    title1 = keep_n_braces(title1, max(1, rules.title_brace_max or 1))

    if rules.desc2_forbid_brace:
        desc2 = unwrap_all_braces(desc2)
        desc1 = keep_first_brace(desc1)
    else:
        if braced_terms(desc1):
            desc1 = keep_first_brace(desc1)
            desc2 = unwrap_all_braces(desc2)
        else:
            desc2 = keep_first_brace(desc2)

    return title1, desc1, desc2


def _contains_any(text: str, words: list[str]) -> bool:
    return any(w and w in text for w in words)


def _left_scan_tokens(text: str, n: int = 8) -> str:
    """标题左侧可扫视区：汉字+数字，忽略{}与标点。"""
    out: list[str] = []
    for ch in unwrap_all_braces(text or ""):
        if HANZI_RE.match(ch) or ch.isdigit():
            out.append(ch)
            if len(out) >= n:
                break
    return "".join(out)


def _has_digit(text: str) -> bool:
    return bool(re.search(r"\d", unwrap_all_braces(text or "")))


def _has_title_trigger(title: str) -> bool:
    bare = unwrap_all_braces(title or "")
    if bare.endswith("下载") and count_hanzi(bare) >= 4:
        return True
    left = _left_scan_tokens(title, 8)
    if _has_digit(left):
        return True
    if any(w in left for w in TITLE_TRIGGER_WORDS):
        return True
    split = _split_title_parts(title)
    if split:
        left_full = unwrap_all_braces(split[1][0])
        if left_full.endswith("下载") and count_hanzi(left_full) >= 4:
            return True
    return False


def _allowed_left_hooks(product: str) -> tuple[str, ...]:
    p = product or "电脑软件"
    return (
        f"{p}一键下载",
        f"{p}即刻下载",
        f"{p}3秒下载",
        f"{p}下载",
        f"2026新版{p}下载",
        f"一键安装{p}",
        f"{p}新版下载",
        "即刻下载",
    )


def _left_product_hook_ok(left: str, product: str) -> bool:
    """第一段：产品名须在{}内，且带触发词。不限定死几个模板，避免20条被收成同一套。"""
    bare = unwrap_all_braces(left or "")
    if not product or product not in bare:
        return True
    if not braced_terms(left):
        return False
    if not _has_title_trigger(left):
        return False
    if re.match(rf"^{re.escape(product)}2026新版", bare):
        return False
    return True


def _left_segment_issues(left: str, product: str) -> list[str]:
    issues: list[str] = []
    if not _has_title_trigger(left):
        issues.append("标题1第一段须含情感触发词（数字/一键/新版/下载/即刻，或产品名+下载）")
    bare = unwrap_all_braces(left or "")
    if product and product in bare and not braced_terms(left):
        issues.append("标题1第一段产品名必须放在{}内，禁止裸写品牌")
    elif product and product in bare and not _left_product_hook_ok(left, product):
        if bare.startswith(product) and ("2026" in bare or "新版" in bare):
            issues.append(
                f"标题1第一段勿写{product}2026新版下载，应写2026新版{{{product}}}下载或{{{product}}}一键下载"
            )
        else:
            issues.append(
                f"标题1第一段产品名须在{{}}内并带触发词（一键/新版/下载/即刻等），勿写{{{product}}}2026新版"
            )
    return issues


def _title_seps_outside_braces(
    title: str, allowed: tuple[str, ...] = DEFAULT_TITLE_SEPS
) -> dict[str, int]:
    """只统计花括号外、且允许的分隔符。"""
    counts = {s: 0 for s in allowed}
    depth = 0
    for ch in title or "":
        if ch == "{":
            depth += 1
        elif ch == "}":
            depth = max(0, depth - 1)
        elif depth == 0 and ch in counts:
            counts[ch] += 1
    return counts


def _forbidden_seps_outside_braces(
    title: str, allowed: tuple[str, ...] = DEFAULT_TITLE_SEPS
) -> list[str]:
    """花括号外出现的不允许分隔符（如 |）。"""
    bad: list[str] = []
    depth = 0
    for ch in title or "":
        if ch == "{":
            depth += 1
        elif ch == "}":
            depth = max(0, depth - 1)
        elif depth == 0 and ch in "-_|" and ch not in allowed:
            bad.append(ch)
    return list(dict.fromkeys(bad))


def _split_title_parts(
    title: str, allowed: tuple[str, ...] = DEFAULT_TITLE_SEPS
) -> tuple[str, list[str]] | None:
    """按花括号外分隔符切成 1～3 段。空段或混用分隔符返回 None。"""
    text = (title or "").strip()
    if not text:
        return None
    counts = _title_seps_outside_braces(text, allowed)
    kinds = [(n, s) for s, n in counts.items() if n > 0]
    if not kinds:
        return "", [text]
    if len(kinds) != 1:
        return None
    n, sep = kinds[0]
    if n > 2:
        return None
    parts: list[str] = []
    buf: list[str] = []
    depth = 0
    for ch in text:
        if ch == "{":
            depth += 1
            buf.append(ch)
        elif ch == "}":
            depth = max(0, depth - 1)
            buf.append(ch)
        elif ch == sep and depth == 0:
            parts.append("".join(buf).strip())
            buf = []
        else:
            buf.append(ch)
    parts.append("".join(buf).strip())
    if not (1 <= len(parts) <= 3) or any(not p for p in parts):
        return None
    return sep, parts


def _mid_extra_hanzi(mid: str) -> int:
    m = re.search(r"\}(.*)$", mid or "")
    return count_hanzi(m.group(1) if m else mid or "")


def _title_sep_issue(
    title: str, allowed: tuple[str, ...] = DEFAULT_TITLE_SEPS
) -> str | None:
    """1～3 段均可；只用 allowed 中的一种；禁止空段、禁止混用。"""
    if not (title or "").strip():
        return "标题1为空"
    forbidden = _forbidden_seps_outside_braces(title, allowed)
    if forbidden:
        return f"标题1禁止使用分隔符{''.join(forbidden)}，只能用{'/'.join(allowed)}"
    counts = _title_seps_outside_braces(title, allowed)
    kinds = [(n, s) for s, n in counts.items() if n > 0]
    if len(kinds) > 1:
        mixed = "".join(s for _, s in kinds)
        return f"标题1混用了分隔符{mixed}，同一条只能用一种"
    if kinds:
        n, sep = kinds[0]
        if n > 2:
            return f"标题1分隔符{sep}出现{n}次，最多两处（三段）"
    if _split_title_parts(title, allowed) is None:
        return "标题1分段不能为空"
    return None


def _segment_has_scene(seg: str) -> bool:
    bare = unwrap_all_braces(seg or "").strip()
    if not bare or bare in _GENERIC_MID_ONLY:
        return False
    if count_hanzi(bare) >= 4:
        return True
    return any(m in bare for m in TITLE_SCENE_MARKERS)


def _mid_has_scene_benefit(mid: str) -> bool:
    return _segment_has_scene(mid)


def _title_formula_issues(
    title: str, product: str = "", rules: PitchRules | None = None
) -> list[str]:
    """校验通顺与下载意图，允许 1/2/3 段，不逼成填空三段式。"""
    issues: list[str] = []
    seps = rules.title_seps if rules else DEFAULT_TITLE_SEPS
    sep_issue = _title_sep_issue(title, seps)
    if sep_issue:
        issues.append(sep_issue)
        return issues
    split = _split_title_parts(title, seps)
    if split is None:
        return issues
    _, parts = split
    left = parts[0]
    blob = unwrap_all_braces(title or "")
    if not any(w in blob for w in ("下载", "安装", "新版")):
        issues.append("标题1须含下载、安装或新版")
    if any(w in (title or "") for w in ("入口通道", "下载入口", "安装入口")):
        issues.append("标题1不要写入口/通道")
    if product and product in blob:
        braced = "".join(braced_terms(title))
        if product not in braced and product.lower() not in braced.lower():
            issues.append("标题1产品名必须放在{}内，禁止裸写品牌")
    if product and product in unwrap_all_braces(left) and not braced_terms(left):
        issues.append("标题1第一段产品名必须放在{}内，禁止裸写品牌")
    if not braced_terms(title):
        issues.append("标题1必须用{}圈起产品名或行业词")
    if len(parts) >= 2:
        scene_part = parts[1]
        bare_scene = unwrap_all_braces(scene_part).strip()
        if bare_scene in _GENERIC_MID_ONLY or bare_scene in _CTA_ONLY_MIDS:
            issues.append("标题1中段要写这个软件在电脑上干什么，不能用正版下载/立即下载/电脑客户端凑字")
        elif count_hanzi(bare_scene) < 6:
            issues.append("标题1中段太短，须写出本产品在电脑上的具体能力")
    min_n = rules.title_min if rules and rules.title_min is not None else 18
    if count_hanzi(title) < min_n and platform_len(title) < PLATFORM_TITLE_MAX:
        issues.append(f"标题1汉字数{count_hanzi(title)}<{min_n}")
    if len(parts) == 3:
        mid_bare = unwrap_all_braces(parts[1] or "").strip()
        if not mid_bare:
            issues.append("标题1中段不能为空")
        if rules and rules.title_need_year and not YEAR_RE.search(parts[1]):
            issues.append("标题1中段须含年份（如2026）")
    return issues


def _is_cad_like_product(product: str) -> bool:
    p = product or ""
    return any(h in p for h in CAD_PRODUCT_HINTS)


def _is_merchant_like_product(product: str) -> bool:
    p = product or ""
    return any(h in p for h in MERCHANT_PRODUCT_HINTS)


def _scene_mismatch_issues(
    product: str,
    title1: str,
    desc1: str,
    desc2: str,
    profile: ProductProfile | None = None,
) -> list[str]:
    """场景词必须与产品品类一致，禁止把 CAD/商家正例套到其它产品。"""
    blob = (title1 or "") + (desc1 or "") + (desc2 or "")
    issues: list[str] = []
    profile = profile or infer_product_profile(product)
    if not _is_cad_like_product(product):
        hits = [t for t in IMAGE_VIEW_TERMS if t in blob]
        if hits:
            issues.append(f"场景词与产品不符（{product}不是看图类）：{'/'.join(hits)}")
    if not _is_merchant_like_product(product):
        hits = [t for t in ORDER_TERMS if t in blob]
        if hits:
            issues.append(f"场景词与产品不符（{product}不是接单/商家类）：{'/'.join(hits)}")
    cross = [t for t in profile.forbidden_terms if t and t in blob]
    if cross:
        issues.append(f"场景词与{profile.label}不符：{'/'.join(cross[:4])}")
    return issues


def _mobile_promo_issues(title1: str, desc1: str, desc2: str) -> list[str]:
    blob = (title1 or "") + (desc1 or "") + (desc2 or "")
    hits = [t for t in MOBILE_PROMO_TERMS if t in blob]
    if hits:
        return [f"禁止非PC推广表述：{'/'.join(hits)}"]
    return []


def _bare_product_issues(product: str, title1: str, desc2: str) -> list[str]:
    if not product:
        return []
    issues: list[str] = []
    split = _split_title_parts(title1)
    if split:
        left = split[1][0]
        if product in unwrap_all_braces(left) and not braced_terms(left):
            issues.append("标题1第一段产品名必须放在{}内，禁止裸写品牌")
    bare_desc2 = unwrap_all_braces(desc2 or "")
    if product in bare_desc2:
        issues.append("描述2裸写处不得重复产品名/品牌名")
    return issues


def _desc2_has_industry_term(desc2: str, title1: str, desc1: str, product: str) -> bool:
    blob = unwrap_all_braces(desc2 or "")
    braced = [t for t in braced_terms(title1) + braced_terms(desc1) if t and t != product]
    if any(t in blob for t in braced):
        return True
    return any(m in blob for m in DESC2_INDUSTRY_MARKERS + TITLE_SCENE_MARKERS)


def _all_title_hooks(
    product: str, rules: PitchRules | None = None, profile: ProductProfile | None = None
) -> tuple[str, ...]:
    if _needs_compact_title(product):
        ind = _short_industry_name(profile, 1)
        return (
            f"{{{ind}}}下载",
            f"{{{ind}}}电脑版下载",
            f"2026新版{{{ind}}}下载",
            f"{{{ind}}}新版下载",
            f"{{{ind}}}正版下载",
            f"{{{ind}}}一键下载",
        )
    if rules and not rules.title_left_allow_brace:
        return PURE_TITLE_HOOKS
    p = product or "电脑软件"
    return (
        f"{{{p}}}下载",
        f"{{{p}}}电脑版下载",
        f"2026新版{{{p}}}下载",
        f"{{{p}}}新版下载",
        f"{{{p}}}正版下载",
        f"{{{p}}}一键下载",
        f"{{{p}}}即刻下载",
        "即刻下载",
        f"{{{p}}}新版安装",
        "新版下载",
        "一键安装",
        f"{{{p}}}电脑客户端",
    )


def _intent_hook(
    product: str,
    seq: int,
    compact: bool = False,
    rules: PitchRules | None = None,
    avoid: set[str] | None = None,
    profile: ProductProfile | None = None,
) -> str:
    """第一段钩子：按正例带{{}}，并避开本批已用过的钩子。"""
    hooks = _all_title_hooks(product, rules, profile=profile)
    if compact:
        hooks = tuple(h for h in hooks if count_hanzi(h) <= 8) or hooks
    avoid_bare = {unwrap_all_braces(x) for x in (avoid or set()) if x}
    unused = [h for h in hooks if unwrap_all_braces(h) not in avoid_bare]
    pool = unused or list(hooks)
    return pool[(max(seq, 1) - 1) % len(pool)]


def _intent_mid_extra(seq: int) -> str:
    return INTENT_MID_EXTRAS[(max(seq, 1) - 1) % len(INTENT_MID_EXTRAS)]


def _clean_mid_extra(extra: str) -> str:
    text = extra or ""
    for junk in _TITLE_JUNK_PADS:
        text = text.replace(junk, "")
    return text.strip()


def _strip_title_junk(title: str) -> str:
    text = title or ""
    for junk in _TITLE_JUNK_PADS:
        text = text.replace(junk, "")
    return text


def _replace_mid_brace_name(
    title: str, new_name: str, seps: tuple[str, ...] = DEFAULT_TITLE_SEPS
) -> str:
    """把标题里第一组 {} 换成行业词/产品名，兼容 1～3 段。"""
    if not title or not new_name:
        return title
    m = re.search(r"\{[^}]+\}", title)
    if not m:
        return title
    return title[: m.start()] + "{" + new_name + "}" + title[m.end() :]


def _mid_extra_text(title: str) -> str:
    split = _split_title_parts(title or "")
    if not split:
        return ""
    parts = split[1]
    if len(parts) < 2:
        return ""
    mid = parts[1]
    return unwrap_all_braces(re.sub(r"\{[^}]+\}", "", mid or "")).strip() or unwrap_all_braces(
        mid or ""
    ).strip()


def _is_concatenated_mid(extra: str) -> bool:
    """「电脑版」再拼「电脑看片」这类叠词，读起来重复。"""
    extra = extra or ""
    if extra.count("电脑") >= 2:
        return True
    if count_hanzi(extra) > 12:
        return True
    for a in _GENERIC_DOWNLOAD_SCENES:
        if extra.startswith(a) and len(extra) > len(a):
            return True
    return False


def _replace_mid_extra(
    title: str, extra: str, seps: tuple[str, ...] = DEFAULT_TITLE_SEPS
) -> str:
    split = _split_title_parts(title or "", seps)
    if not split or not extra:
        return title
    sep, parts = split
    if len(parts) == 1:
        use_sep = sep or (seps[0] if seps else "-")
        return f"{parts[0]}{use_sep}{extra}"
    mid = parts[1]
    m = re.search(r"\{[^}]+\}", mid)
    if m:
        parts[1] = mid[: m.end()] + extra
    else:
        parts[1] = extra
    use_sep = sep or (seps[0] if seps else "-")
    return use_sep.join(parts)


def _force_unique_title(
    title: str,
    product: str,
    rules: PitchRules,
    profile: ProductProfile,
    seq: int,
    seen_title: set[str],
    left_counts: dict[str, int],
    mid_counts: dict[str, int],
) -> str:
    """拼出一条标题指纹未出现过、钩子最多2次、中段卖点未用过的标题。"""
    seps = rules.title_seps or DEFAULT_TITLE_SEPS
    hooks = list(_all_title_hooks(product, rules, profile=profile))
    scenes = [
        s
        for s in list(profile.scene_terms) + list(_UNIQUE_MID_BANK)
        if s
        and s not in _TITLE_JUNK_PADS
        and s not in _GENERIC_MID_ONLY
        and s not in _GENERIC_DOWNLOAD_SCENES
        and s not in _CTA_ONLY_MIDS
        and not _is_concatenated_mid(s)
        and count_hanzi(s) >= 6
    ]
    scenes = list(dict.fromkeys(scenes))
    candidates: list[str] = []
    if title:
        candidates.append(title)
    for hi, hook in enumerate(hooks):
        left_bare = unwrap_all_braces(hook)
        if left_counts.get(left_bare, 0) >= MAX_LEFT_REUSE:
            continue
        for extra in scenes:
            mid_fp = _mid_core_fp(extra)
            if mid_fp and mid_counts.get(mid_fp, 0) >= MAX_MID_REUSE:
                continue
            sep = seps[(seq + hi) % len(seps)]
            cand = f"{hook}{sep}{extra}"
            min_n = rules.title_min or 18
            if count_hanzi(cand) < min_n:
                three = f"{hook}{sep}{extra}{sep}立即下载"
                if platform_len(three) <= PLATFORM_TITLE_MAX:
                    cand = three
            if platform_len(cand) > PLATFORM_TITLE_MAX:
                continue
            if count_hanzi(cand) < min_n:
                continue
            if extra in _CTA_ONLY_MIDS:
                continue
            candidates.append(cand)
    for cand in candidates:
        if _title_collides(
            cand, seen_title, left_counts, mid_counts,
            max_left=MAX_LEFT_REUSE, max_mid=MAX_MID_REUSE,
        ):
            continue
        return cand
    return _force_compact_title(
        product,
        rules,
        profile,
        seq,
        avoid_fps=seen_title,
        avoid_lefts=left_counts,
        avoid_mids=mid_counts,
        max_left=MAX_LEFT_REUSE,
        max_mid=MAX_MID_REUSE,
    )


def _title_needs_repair(title: str, product: str, rules: PitchRules) -> bool:
    if not (title or "").strip():
        return True
    if any(j in title for j in _TITLE_JUNK_PADS):
        return True
    if _name_contains_banned(unwrap_all_braces(title or "")):
        return True
    if _needs_compact_title(product):
        bare = unwrap_all_braces(title or "")
        if product and product in bare:
            return True
        replaced = apply_local_replacements(product)
        if replaced and replaced != product and replaced in bare:
            return True
    if _is_concatenated_mid(_mid_extra_text(title)):
        return True
    if _title_formula_issues(title, product, rules):
        return True
    n = len(braced_terms(title))
    if n < 1 or n > max(1, rules.title_brace_max or 1):
        return True
    if rules.title_min is not None and count_hanzi(title) < rules.title_min:
        return True
    if platform_len(title) > PLATFORM_TITLE_MAX:
        return True
    if not _braces_ok(title):
        return True
    return False


def _insert_product_brace(text: str, product: str) -> str:
    if braced_terms(text):
        return keep_first_brace(text)
    if not product:
        return text
    match = re.search(re.escape(product), text, flags=re.IGNORECASE)
    if match:
        return text[: match.start()] + "{" + match.group(0) + "}" + text[match.end() :]
    return "{" + product + "}" + text


def repair_title(
    title: str,
    product: str,
    rules: PitchRules,
    seq: int = 1,
    profile: ProductProfile | None = None,
    avoid_hooks: set[str] | None = None,
) -> str:
    """模型已通顺则保留；否则重拼 2 段卖点标题，不再填空成三段两层{}。"""
    profile = profile or infer_product_profile(product)
    title = _strip_title_junk(title or "")
    if (
        title
        and not avoid_hooks
        and not _title_needs_repair(title, product, rules)
        and platform_len(title) <= PLATFORM_TITLE_MAX
        and _braces_ok(title)
    ):
        return title
    return _force_compact_title(
        product,
        rules,
        profile,
        seq,
        avoid_lefts={h: MAX_LEFT_REUSE for h in avoid_hooks} if avoid_hooks else None,
        max_left=MAX_LEFT_REUSE,
        max_mid=MAX_MID_REUSE,
    )


def repair_desc1(
    desc1: str,
    product: str,
    rules: PitchRules,
    profile: ProductProfile | None = None,
) -> str:
    text = _swap_empty_use(desc1 or "", _one_line_intro(product, profile))
    if rules.forbid_vague:
        text = text.replace("好用", "顺手").replace("强大", "专业")
    if rules.desc1_require_brace:
        text = _insert_product_brace(text, product)
    if rules.desc1_must_dl or rules.desc_must_any:
        if "下载" not in text and "安装" not in text:
            text = text.rstrip("，。,. !！") + "马上安装!"
    if rules.desc1_max is not None:
        while count_hanzi(text) > rules.desc1_max and text:
            text = text[:-1]
    return text


def repair_desc2(
    desc2: str,
    desc1: str,
    rules: PitchRules,
    product: str = "",
    seq: int = 1,
    title1: str = "",
    profile: ProductProfile | None = None,
) -> str:
    profile = profile or infer_product_profile(product)
    text = _swap_empty_use(unwrap_all_braces(desc2 or ""), _one_line_intro(product, profile))
    text = _strip_forbidden_terms(text, profile)
    if rules.forbid_vague:
        text = text.replace("好用", "顺手").replace("强大", "专业")
    if rules.desc2_need_diff and not _contains_any(text, list(DESC2_DIFF_WORDS)):
        prefix = DESC2_DIFF_PREFIXES[(max(seq, 1) - 1) % len(DESC2_DIFF_PREFIXES)]
        text = prefix + text
    if rules.desc2_need_digit and not _has_digit(text):
        text = "3步" + text
    if rules.desc2_need_cta and not _contains_any(text, list(DESC2_CTA_PHRASES)):
        text = text.rstrip("，。,. ") + "立即下载"
    if rules.desc_must_any and not (
        _contains_any(desc1, rules.desc_must_any) or _contains_any(text, rules.desc_must_any)
    ):
        if "下载" not in text and "安装" not in text:
            text = text.rstrip("，。,. ") + "立即下载"
    if rules.desc2_need_term and not _desc2_has_industry_term(text, title1, desc1, product):
        if rules.forbid_bare_product:
            marker = profile.scene_terms[(max(seq, 1) - 1) % len(profile.scene_terms)]
            if marker not in text and not any(t in text for t in profile.forbidden_terms):
                text = marker + text
        elif product:
            text = product + text
    text = _strip_forbidden_terms(text, profile)
    if rules.desc2_max is not None:
        while count_hanzi(text) > rules.desc2_max and text:
            text = text[:-1]
            if rules.desc2_need_cta and not _contains_any(text, list(DESC2_CTA_PHRASES)):
                text = text.rstrip("，。,. ") + "立即下载"
                break
    return text


def repair_creative_fields(
    creative: dict,
    product: str,
    rules: PitchRules,
    profile: ProductProfile | None = None,
) -> tuple[str, str, str]:
    profile = profile or infer_product_profile(product)
    try:
        seq = int(creative.get("序号") or 1)
    except (TypeError, ValueError):
        seq = 1
    title1 = _strip_title_junk(creative.get("标题1", "") or "")
    if _title_needs_repair(title1, product, rules):
        title1 = repair_title(title1, product, rules, seq=seq, profile=profile)
    n_fb = rules.industry_fallback or 0
    if n_fb and seq <= n_fb and not _needs_compact_title(product):
        title1 = _replace_mid_brace_name(
            title1, _industry_fallback_word(seq, profile), rules.title_seps or DEFAULT_TITLE_SEPS
        )
    title1 = _swap_empty_use(title1, _one_line_intro(product, profile))
    desc1 = repair_desc1(creative.get("描述1", ""), product, rules, profile=profile)
    desc2 = repair_desc2(
        creative.get("描述2", ""),
        desc1,
        rules,
        product=product,
        seq=seq,
        title1=title1,
        profile=profile,
    )
    desc1 = _strip_forbidden_terms(desc1, profile)
    desc2 = _strip_forbidden_terms(desc2, profile)
    return title1, desc1, desc2


def validate_pitch_format(
    creative: dict, product: str, rules: PitchRules
) -> list[str]:
    """仅校验 pitch 中能解析出的规则；pitch 改了，这里跟着变。"""
    issues: list[str] = []
    title1 = creative.get("标题1", "")
    desc1 = creative.get("描述1", "")
    desc2 = creative.get("描述2", "")
    if not _braces_ok(title1):
        issues.append("标题1花括号不完整")

    title_len = count_hanzi(title1)
    if rules.title_min is not None and title_len < rules.title_min:
        issues.append(f"标题1汉字数{title_len}<{rules.title_min}")
    if rules.title_max is not None and title_len > rules.title_max:
        issues.append(f"标题1汉字数{title_len}>{rules.title_max}")

    if rules.title_require_brace and not braced_terms(title1):
        issues.append("标题1缺少用{}圈起的词")
    n_title_braces = len(braced_terms(title1))
    max_braces = max(1, rules.title_brace_max or 1)
    if n_title_braces > max_braces:
        issues.append(f"标题1存在{n_title_braces}组{{}}，正例最多{max_braces}组")

    if rules.desc1_min is not None and count_hanzi(desc1) < rules.desc1_min:
        issues.append(f"描述1汉字数{count_hanzi(desc1)}<{rules.desc1_min}")
    if rules.desc1_max is not None and count_hanzi(desc1) > rules.desc1_max:
        issues.append(f"描述1汉字数{count_hanzi(desc1)}>{rules.desc1_max}")
    if rules.desc1_require_brace and not braced_terms(desc1):
        issues.append("描述1缺少用{}圈起的词")

    if rules.desc2_min is not None and count_hanzi(desc2) < rules.desc2_min:
        issues.append(f"描述2汉字数{count_hanzi(desc2)}<{rules.desc2_min}")
    if rules.desc2_max is not None and count_hanzi(desc2) > rules.desc2_max:
        issues.append(f"描述2汉字数{count_hanzi(desc2)}>{rules.desc2_max}")
    if rules.desc2_forbid_brace and braced_terms(desc2):
        issues.append("描述2不应使用{}")

    if not rules.desc2_forbid_brace:
        desc_braces = len(braced_terms(desc1)) + len(braced_terms(desc2))
        if desc_braces > 1:
            issues.append(f"描述1与描述2合计存在{desc_braces}组{{}}，应仅保留1组")

    if rules.title_must_any and not _contains_any(title1, rules.title_must_any):
        issues.append("标题1缺少「" + "」或「".join(rules.title_must_any) + "」")

    if rules.desc_must_any and not (
        _contains_any(desc1, rules.desc_must_any)
        or _contains_any(desc2, rules.desc_must_any)
    ):
        issues.append("描述中缺少「" + "」或「".join(rules.desc_must_any) + "」")

    if rules.title_need_trigger and not _has_title_trigger(title1):
        issues.append("标题1左侧缺少情感触发（数字或一键/新版/下载）")
    issues.extend(_title_formula_issues(title1, product, rules))
    if rules.desc2_need_digit and not _has_digit(desc2):
        issues.append("描述2缺少数字效果")
    if rules.desc2_need_cta and not _contains_any(desc2, list(DESC2_CTA_PHRASES)):
        issues.append("描述2缺少行动号召（立即下载/马上安装）")
    if rules.desc2_need_diff and not _contains_any(desc2, list(DESC2_DIFF_WORDS)):
        issues.append("描述2缺少具体能力或差异（支持/纯净/兼容Win等）")
    if rules.desc1_must_dl and not ("下载" in desc1 or "安装" in desc1):
        issues.append("描述1须含「下载」或「安装」")
    if rules.desc2_need_term:
        if rules.forbid_bare_product and product and product in unwrap_all_braces(desc2):
            issues.append("描述2裸写处不得重复产品名/品牌名")
        elif not _desc2_has_industry_term(desc2, title1, desc1, product):
            issues.append("描述2须含行业词且不能用{}")
    if rules.forbid_vague:
        blob = title1 + desc1 + desc2
        hits = [w for w in VAGUE_WORDS if w in blob]
        if hits:
            issues.append("出现空泛夸词：" + "/".join(hits))
    spoken_blob = unwrap_all_braces(title1 + desc1 + desc2)
    spoken_hits = [w for w in SPOKEN_MARKERS if w in spoken_blob]
    if spoken_hits:
        issues.append("口气偏口语：" + "/".join(spoken_hits) + "。改成卡片上的介绍短句")
    if _EMPTY_USE_RE.search(spoken_blob):
        issues.append("「打开就能用/装好即用」要改成这个软件做什么的一句介绍，不要留空话")
    if rules.forbid_promo:
        blob = title1 + desc1 + desc2
        hits = [w for w in PROMO_WORDS if w in blob]
        if hits:
            issues.append("出现促销话术：" + "/".join(hits))

    issues.extend(_scene_mismatch_issues(product, title1, desc1, desc2))
    if rules.forbid_bare_product:
        issues.extend(_bare_product_issues(product, title1, desc2))
    if rules.forbid_mobile_promo:
        issues.extend(_mobile_promo_issues(title1, desc1, desc2))

    t_len = platform_len(title1)
    if t_len > PLATFORM_TITLE_MAX:
        issues.append(f"标题投放长度{t_len}>{PLATFORM_TITLE_MAX}")
    d_len = platform_len(desc1 + desc2)
    if d_len > PLATFORM_DESC_COMBINED_MAX:
        issues.append(f"描述合计投放长度{d_len}>{PLATFORM_DESC_COMBINED_MAX}")

    return issues


def parse_creative_json_object(content: str, creative: dict) -> dict:
    content = content.strip()
    if content.startswith("```"):
        content = re.sub(r"^```(?:json)?\s*", "", content)
        content = re.sub(r"\s*```$", "", content).strip()
    try:
        data = json.loads(content)
    except json.JSONDecodeError:
        match = re.search(r"\{.*\}", content, re.DOTALL)
        if not match:
            raise ValueError(f"改写结果无法解析：{content[:300]}")
        data = json.loads(match.group(0))

    intent = str(
        data.get("intent_type") or data.get("创意意图类型") or creative.get("创意意图类型") or ""
    ).strip()
    title1 = str(data.get("title1") or data.get("标题1") or "").strip()
    desc1 = str(data.get("desc1") or data.get("描述1") or "").strip()
    desc2 = str(data.get("desc2") or data.get("描述2") or "").strip()
    if not (title1 and desc1 and desc2):
        raise ValueError("改写结果字段不完整")
    return {
        **creative,
        "创意意图类型": intent or creative.get("创意意图类型", ""),
        "标题1": title1,
        "描述1": desc1,
        "描述2": desc2,
    }


def rewrite_creative_fields(
    client: "OpenAI",
    model: str,
    product: str,
    creative: dict,
    issues: list[str],
    blocklist: list[str],
    rules: PitchRules,
    reasoning_effort: str = "high",
    thinking: bool = False,
    product_context: str = "",
) -> dict:
    banned = "、".join(blocklist) if blocklist else "（无）"
    issue_text = "；".join(issues) if issues else "需整体优化"
    checklist = "\n".join(f"- {line}" for line in rules.summary_lines()) or "- 按话术要求"
    ctx = (product_context.rstrip() + "\n\n") if product_context else ""
    prompt = f"""{ctx}请改写下面这条搜索广告创意，必须同时修复所有问题，并严格遵守 pitch 解析出的规则。
产品：{product}
当前问题：{issue_text}
违禁词（不得出现）：{banned}

规则清单（来自 pitch.txt 解析）：
{checklist}
投放硬限制：标题≤{PLATFORM_TITLE_MAX}字符；描述1+描述2合计≤{PLATFORM_DESC_COMBINED_MAX}字符（去空白后计）。
标题1优先写成 2 段，中段是这个软件在电脑上办成的事。默认只要 1 组{{}}。
去掉{{}}后必须仍是通顺中文。不要硬凑两层{{}}，不要用口号凑第二段。
分隔符只能用 - 或 _，禁止 |。
描述1和描述2是同一段，先写整段再切开，后半接着前半。写成介绍短句，不要操作说明。禁止：想在、要在、在电脑上、在电脑安装、这款、随时、就能、就装、装了、让你。出现「打开就能用、装好即用、即装即用」时，不要删掉，改成这个软件做什么的一句介绍。不要「找不到入口就装」，不要「绿色无广告3步」。描述2禁止裸写产品名。

标题1原文要求：{rules.title_clause or '见话术'}
描述1原文要求：{rules.desc1_clause or '见话术'}
描述2原文要求：{rules.desc2_clause or '见话术'}

仅输出一个 JSON 对象：{{"intent_type":"...","title1":"...","desc1":"...","desc2":"..."}}

原文：
创意意图类型：{creative.get("创意意图类型", "")}
标题1：{creative["标题1"]}
描述1：{creative["描述1"]}
描述2：{creative["描述2"]}
"""
    raw = call_model(
        client, model, prompt, reasoning_effort=reasoning_effort, thinking=thinking
    )
    return parse_creative_json_object(raw, creative)


def sanitize_creatives(
    client: "OpenAI",
    model: str,
    product: str,
    creatives: list[dict],
    blocklist: list[str],
    rules: PitchRules,
    max_retries: int = 2,
    reasoning_effort: str = "high",
    thinking: bool = False,
    product_context: str = "",
    profile: ProductProfile | None = None,
) -> list[dict]:
    profile = profile or infer_product_profile(product)
    cleaned: list[dict] = []
    for row in creatives:
        current = dict(row)
        for attempt in range(max_retries + 1):
            for field_name in ("标题1", "描述1", "描述2"):
                current[field_name] = apply_local_replacements(current[field_name])

            t, d1, d2 = normalize_brace_quota(
                current["标题1"], current["描述1"], current["描述2"], rules
            )
            current["标题1"], current["描述1"], current["描述2"] = t, d1, d2

            hits: list[str] = []
            for field_name in ("标题1", "描述1", "描述2"):
                hits.extend(find_banned_words(current[field_name], blocklist))
            hits = list(dict.fromkeys(hits))
            format_issues = validate_pitch_format(current, product, rules)
            issues = [f"违禁词:{w}" for w in hits] + format_issues

            if issues:
                t, d1, d2 = repair_creative_fields(current, product, rules, profile=profile)
                t, d1, d2 = normalize_brace_quota(t, d1, d2, rules)
                t, d1, d2 = enforce_platform_limits(t, d1, d2)
                current["标题1"], current["描述1"], current["描述2"] = t, d1, d2
                hits = []
                for field_name in ("标题1", "描述1", "描述2"):
                    hits.extend(find_banned_words(current[field_name], blocklist))
                hits = list(dict.fromkeys(hits))
                format_issues = validate_pitch_format(current, product, rules)
                issues = [f"违禁词:{w}" for w in hits] + format_issues
            if not issues:
                break

            # 仅长度超限时，本地截断后再校验一次，减少无谓改写
            length_only = all(
                ("投放长度" in x) or ("汉字数" in x and ">" in x) for x in format_issues
            ) and not hits
            if length_only and attempt < max_retries:
                t, d1, d2 = enforce_platform_limits(
                    current["标题1"], current["描述1"], current["描述2"]
                )
                current["标题1"], current["描述1"], current["描述2"] = t, d1, d2
                format_issues = validate_pitch_format(current, product, rules)
                issues = format_issues
                if not issues:
                    break

            if attempt >= max_retries:
                print(
                    f"  ! 序号 {current['序号']} 仍未通过校验：{issues}",
                    file=sys.stderr,
                )
                break

            print(f"  → 序号 {current['序号']} 未通过校验：{issues}，正在改写...")
            try:
                current = rewrite_creative_fields(
                    client,
                    model,
                    product,
                    current,
                    issues,
                    blocklist,
                    rules,
                    reasoning_effort=reasoning_effort,
                    thinking=thinking,
                    product_context=product_context,
                )
            except Exception as exc:
                print(f"  ! 改写失败：{exc}", file=sys.stderr)
                break

        cleaned.append(current)
    _apply_batch_pitch_rules(cleaned, product, rules, profile=profile)
    _ensure_unique_creatives(cleaned, product, rules, profile)
    remain = _batch_uniqueness_issues(cleaned)
    if remain:
        _ensure_unique_creatives(cleaned, product, rules, profile)
        remain = _batch_uniqueness_issues(cleaned)
        if remain:
            print(f"  ! 去重后仍有问题：{'；'.join(remain[:4])}", file=sys.stderr)
    return cleaned


def _strip_trailing_cta(text: str) -> str:
    out = (text or "").strip()
    changed = True
    while changed and out:
        changed = False
        for cta in sorted(TITLE_RIGHT_CTA, key=len, reverse=True):
            if out.endswith(cta):
                out = out[: -len(cta)].rstrip("-_ ，,")
                changed = True
                break
    return out


def _title_core_fp(title: str) -> str:
    """投放后台查重看的是去掉 {} 通配槽之后的字，不是展开括号后的全文。"""
    visible = re.sub(r"\{[^{}]*\}", "", title or "")
    return re.sub(r"[-_\s]+", "", _strip_trailing_cta(visible))


def _mid_core_fp(mid: str) -> str:
    return re.sub(r"[-_\s]+", "", _strip_trailing_cta(unwrap_all_braces(mid or "")))


def _title_fingerprint(title: str) -> str:
    return _title_core_fp(title)


def _left_fingerprint(title: str) -> str:
    split = _split_title_parts(title or "")
    if not split:
        return _title_fingerprint(title)
    return unwrap_all_braces(split[1][0])


def _title_collides(
    title: str,
    seen_fp: set[str],
    left_counts: dict[str, int],
    mid_counts: dict[str, int],
    max_left: int = MAX_LEFT_REUSE,
    max_mid: int = MAX_MID_REUSE,
) -> bool:
    fp = _title_core_fp(title)
    if not fp or fp in seen_fp:
        return True
    left = _left_fingerprint(title)
    if left and left_counts.get(left, 0) >= max_left:
        return True
    mid = _mid_core_fp(_mid_extra_text(title))
    if mid and mid_counts.get(mid, 0) >= max_mid:
        return True
    return False


def _desc_fingerprint(text: str) -> str:
    return re.sub(r"\s+", "", unwrap_all_braces(text or ""))[:16]


def _batch_uniqueness_issues(rows: list[dict]) -> list[str]:
    issues: list[str] = []
    seen_fp: set[str] = set()
    left_counts: dict[str, int] = {}
    mid_counts: dict[str, int] = {}
    seen_d1: set[str] = set()
    seen_d2: set[str] = set()
    for i, row in enumerate(rows, start=1):
        title = row.get("标题1") or ""
        fp = _title_core_fp(title)
        if not fp:
            issues.append(f"第{i}条标题为空")
        elif fp in seen_fp:
            issues.append(f"第{i}条标题与已有创意重复")
        else:
            seen_fp.add(fp)
        left = _left_fingerprint(title)
        if left:
            left_counts[left] = left_counts.get(left, 0) + 1
        mid = _mid_core_fp(_mid_extra_text(title))
        if mid:
            if mid_counts.get(mid, 0) >= MAX_MID_REUSE:
                issues.append(f"第{i}条中段卖点重复")
            mid_counts[mid] = mid_counts.get(mid, 0) + 1
        k1 = _desc_fingerprint(row.get("描述1") or "")
        if k1 and k1 in seen_d1:
            issues.append(f"第{i}条描述1重复")
        elif k1:
            seen_d1.add(k1)
        k2 = _desc_fingerprint(row.get("描述2") or "")
        if k2 and k2 in seen_d2:
            issues.append(f"第{i}条描述2重复")
        elif k2:
            seen_d2.add(k2)
    for left, n in left_counts.items():
        if n > MAX_LEFT_REUSE:
            issues.append(f"钩子「{left}」用了{n}次，最多{MAX_LEFT_REUSE}次")
    return issues


def _ensure_unique_creatives(
    rows: list[dict],
    product: str,
    rules: PitchRules,
    profile: ProductProfile | None = None,
) -> None:
    """同一产品20条必须互不重复：标题全文、钩子、中段卖点、描述1/描述2均不得撞车。"""
    profile = profile or infer_product_profile(product)
    seen_title: set[str] = set()
    left_counts: dict[str, int] = {}
    mid_counts: dict[str, int] = {}
    seen_d1: set[str] = set()
    seen_d2: set[str] = set()
    used_left: set[str] = set()
    scene_pool = [
        s
        for s in list(profile.scene_terms) + list(_UNIQUE_MID_BANK)
        if s
        and s not in _TITLE_JUNK_PADS
        and s not in _GENERIC_MID_ONLY
        and s not in _GENERIC_DOWNLOAD_SCENES
        and s not in _CTA_ONLY_MIDS
        and not _is_concatenated_mid(s)
        and count_hanzi(s) >= 6
    ]
    scene_pool = list(dict.fromkeys(scene_pool))
    generic_pains = ("搜不到下载入口", "只要电脑版", "安装失败", "安装到一半失败", "找不到电脑版")
    pains = [p for p in (profile.pain_points or ()) if p not in generic_pains]
    if not pains:
        pains = list(profile.pain_points or ())

    def compact(seq: int, extra: int = 0) -> str:
        return _force_compact_title(
            product,
            rules,
            profile,
            seq + extra,
            avoid_fps=seen_title,
            avoid_lefts=left_counts,
            avoid_mids=mid_counts,
            max_left=MAX_LEFT_REUSE,
            max_mid=MAX_MID_REUSE,
        )

    for i, row in enumerate(rows):
        seq = i + 1
        title = row.get("标题1") or ""
        for try_i in range(12):
            if not _title_collides(
                title, seen_title, left_counts, mid_counts,
                max_left=MAX_LEFT_REUSE, max_mid=MAX_MID_REUSE,
            ) and not _title_needs_repair(title, product, rules):
                break
            unused = [
                s for s in scene_pool
                if mid_counts.get(_mid_core_fp(s), 0) < MAX_MID_REUSE
            ]
            if unused and _mid_extra_text(title):
                cand = _replace_mid_extra(title, unused[try_i % len(unused)])
                if (
                    not _title_needs_repair(cand, product, rules)
                    and not _title_collides(
                        cand, seen_title, left_counts, mid_counts,
                        max_left=MAX_LEFT_REUSE, max_mid=MAX_MID_REUSE,
                    )
                ):
                    title = cand
                    continue
            title = compact(seq, try_i)
        if _title_collides(
            title, seen_title, left_counts, mid_counts,
            max_left=MAX_LEFT_REUSE, max_mid=MAX_MID_REUSE,
        ) or _title_needs_repair(title, product, rules):
            title = _force_unique_title(
                title, product, rules, profile, seq, seen_title, left_counts, mid_counts
            )
        if _title_collides(
            title, seen_title, left_counts, mid_counts,
            max_left=MAX_LEFT_REUSE, max_mid=MAX_MID_REUSE,
        ):
            title = compact(seq, 17)
        if _title_collides(
            title, seen_title, left_counts, mid_counts,
            max_left=MAX_LEFT_REUSE, max_mid=MAX_MID_REUSE,
        ):
            name = _short_industry_name(profile, seq)
            for extra in scene_pool:
                if mid_counts.get(_mid_core_fp(extra), 0) >= MAX_MID_REUSE:
                    continue
                cand = f"{{{name}}}电脑版下载-{extra}"
                if not _title_collides(
                    cand, seen_title, left_counts, mid_counts,
                    max_left=MAX_LEFT_REUSE, max_mid=MAX_MID_REUSE,
                ):
                    title = cand
                    break
        row["标题1"] = title
        fp = _title_core_fp(title)
        left = _left_fingerprint(title)
        mid_extra = _mid_core_fp(_mid_extra_text(title))
        if fp and fp not in seen_title:
            seen_title.add(fp)
            left_counts[left] = left_counts.get(left, 0) + 1
            if mid_extra:
                mid_counts[mid_extra] = mid_counts.get(mid_extra, 0) + 1
            used_left.add(left)

        d1 = row.get("描述1") or ""
        ind = _short_industry_name(profile, seq)
        scene = _scene_extra_for_product(product, seq, profile)
        for try_i in range(max(3, len(pains) or 1)):
            k1 = _desc_fingerprint(d1)
            if k1 and k1 not in seen_d1:
                break
            pain = pains[try_i % len(pains)] if pains else scene
            word = _short_industry_name(profile, seq + try_i)
            templates = (
                f"一款{{{word}}}，{pain}",
                f"{{{word}}}支持{scene}",
                f"{pain}，{{{word}}}可处理",
            )
            d1 = repair_desc1(templates[try_i % 3], product, rules)
        k1 = _desc_fingerprint(d1)
        if not k1 or k1 in seen_d1:
            extra = scene_pool[i % len(scene_pool)] if scene_pool else scene
            d1 = repair_desc1(
                f"一款{{{ind}}}，支持{extra}",
                product,
                rules,
            )
            k1 = _desc_fingerprint(d1)
            if k1 in seen_d1:
                d1 = repair_desc1(
                    f"{{{ind}}}支持{extra}",
                    product,
                    rules,
                )
                k1 = _desc_fingerprint(d1)
        row["描述1"] = d1
        if k1 and k1 not in seen_d1:
            seen_d1.add(k1)

        d2 = row.get("描述2") or ""
        for try_i in range(len(DESC2_DIFF_PREFIXES) + 2):
            k2 = _desc_fingerprint(d2)
            if k2 and k2 not in seen_d2:
                break
            prefix = DESC2_DIFF_PREFIXES[try_i % len(DESC2_DIFF_PREFIXES)]
            rest = unwrap_all_braces(d2)
            for p in DESC2_DIFF_PREFIXES:
                if rest.startswith(p):
                    rest = rest[len(p) :]
                    break
            d2 = repair_desc2(
                prefix + rest,
                row.get("描述1", ""),
                rules,
                product=product,
                seq=seq + try_i,
                title1=row.get("标题1", ""),
                profile=profile,
            )
        k2 = _desc_fingerprint(d2)
        if not k2 or k2 in seen_d2:
            d2 = repair_desc2(
                DESC2_DIFF_PREFIXES[i % len(DESC2_DIFF_PREFIXES)]
                + f"{(seq % 5) + 1}分钟装好立即下载",
                row.get("描述1", ""),
                rules,
                product=product,
                seq=seq,
                title1=row.get("标题1", ""),
                profile=profile,
            )
            k2 = _desc_fingerprint(d2)
        row["描述2"] = d2
        if k2 and k2 not in seen_d2:
            seen_d2.add(k2)


def _apply_batch_pitch_rules(
    rows: list[dict], product: str, rules: PitchRules, profile: ProductProfile | None = None
) -> None:
    """意图每类至少2条；前 N 条标题用行业词兜底。"""
    profile = profile or infer_product_profile(product)
    if not rows:
        return
    cycle = INTENT_CYCLE
    counts: dict[str, int] = {}
    for row in rows:
        cur = (row.get("创意意图类型") or "").strip()
        if cur in cycle:
            counts[cur] = counts.get(cur, 0) + 1
    for i, row in enumerate(rows):
        row["序号"] = i + 1
        cur = (row.get("创意意图类型") or "").strip()
        if cur not in cycle:
            need = min(cycle, key=lambda t: counts.get(t, 0))
            row["创意意图类型"] = need
            counts[need] = counts.get(need, 0) + 1
    for t in cycle:
        while counts.get(t, 0) < 2:
            donor = max(cycle, key=lambda x: counts.get(x, 0))
            if counts.get(donor, 0) <= 2:
                break
            moved = False
            for row in rows:
                if row.get("创意意图类型") == donor:
                    row["创意意图类型"] = t
                    counts[donor] -= 1
                    counts[t] = counts.get(t, 0) + 1
                    moved = True
                    break
            if not moved:
                break
    n_fb = rules.industry_fallback or 0
    for i, row in enumerate(rows):
        if n_fb and i < n_fb and not _needs_compact_title(product):
            industry = _industry_fallback_word(i + 1, profile)
            row["标题1"] = _replace_mid_brace_name(
                row.get("标题1", ""), industry, rules.title_seps or DEFAULT_TITLE_SEPS
            )
            t, d1, d2 = normalize_brace_quota(
                row["标题1"], row["描述1"], row["描述2"], rules
            )
            t, d1, d2 = enforce_platform_limits(
                t, d1, d2, product=product, rules=rules, profile=profile, seq=i + 1
            )
            row["标题1"], row["描述1"], row["描述2"] = t, d1, d2


def extract_json_array(content: str) -> list[dict]:
    content = content.strip()
    if content.startswith("```"):
        content = re.sub(r"^```(?:json)?\s*", "", content)
        content = re.sub(r"\s*```$", "", content)
        content = content.strip()

    try:
        data = json.loads(content)
    except json.JSONDecodeError:
        match = re.search(r"\[.*\]", content, re.DOTALL)
        if not match:
            raise ValueError(f"模型返回无法解析为 JSON：\n{content[:500]}")
        data = json.loads(match.group(0))

    if not isinstance(data, list):
        raise ValueError("模型返回的 JSON 不是数组")
    return data


def normalize_creatives(
    items: list[dict], product: str, count: int | None = None
) -> list[dict]:
    creatives = []
    for i, item in enumerate(items, start=1):
        if not isinstance(item, dict):
            continue
        intent = str(
            item.get("intent_type") or item.get("创意意图类型") or item.get("intent") or ""
        ).strip()
        title1 = str(item.get("title1") or item.get("标题1") or "").strip()
        desc1 = str(item.get("desc1") or item.get("描述1") or "").strip()
        desc2 = str(item.get("desc2") or item.get("描述2") or "").strip()
        if not (title1 and desc1 and desc2):
            continue
        creatives.append(
            {
                "序号": i,
                "产品": product,
                "创意意图类型": intent or "未标注",
                "标题1": title1,
                "描述1": desc1,
                "描述2": desc2,
            }
        )
    if not creatives:
        raise ValueError(f"产品「{product}」未解析出有效创意")
    if count and len(creatives) > count:
        creatives = creatives[:count]
        for i, row in enumerate(creatives, start=1):
            row["序号"] = i
    return creatives


def call_model(
    client: "OpenAI",
    model: str,
    prompt: str,
    reasoning_effort: str = "high",
    thinking: bool = False,
) -> str:
    kwargs: dict = {
        "model": model,
        "messages": [
            {
                "role": "system",
                "content": (
                    "你是资深 SEM 创意文案专家，专注 PC 端软件（Win/电脑/桌面客户端）的下载安装推广。"
                    "严格按用户提供的 pitch 话术、产品品类约束与输出格式要求作答，输出合法 JSON。"
                    "场景词与痛点必须与产品真实功能一致，禁止张冠李戴（如把社交/互传/输入法写成 CAD 专业看图）。"
                ),
            },
            {"role": "user", "content": prompt},
        ],
    }
    if thinking:
        kwargs["reasoning_effort"] = reasoning_effort
        kwargs["extra_body"] = {"thinking": {"type": "enabled"}}
    else:
        kwargs["temperature"] = 0.8
        kwargs["extra_body"] = {"thinking": {"type": "disabled"}}

    response = client.chat.completions.create(**kwargs)
    content = response.choices[0].message.content
    if not content:
        raise ValueError("模型返回空内容")
    return content


CSV_FIELDS = ["序号", "产品", "创意意图类型", "标题1", "描述1", "描述2"]


def init_csv(path: Path) -> None:
    """仅在文件不存在时写表头。已有文件禁止调用（会覆盖）。"""
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        csv.DictWriter(f, fieldnames=CSV_FIELDS).writeheader()


def append_csv(path: Path, rows: list[dict]) -> None:
    """每完成一个产品立即追加写入，避免全部跑完才落盘。"""
    with path.open("a", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=CSV_FIELDS)
        writer.writerows(rows)
        f.flush()


def load_all_csv_rows(path: Path) -> list[dict]:
    if not path.exists() or path.stat().st_size == 0:
        return []
    with path.open(encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))


def write_csv_rows(path: Path, rows: list[dict]) -> None:
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=CSV_FIELDS)
        writer.writeheader()
        writer.writerows(rows)


def fix_csv_file(
    csv_path: Path,
    pitch_path: Path,
    product_details_path: Path,
    products_filter: list[str] | None = None,
) -> tuple[int, int]:
    """不调用模型，按 pitch + 产品品类本地修复 creatives.csv。"""
    rules = parse_pitch_rules(load_pitch(pitch_path))
    blocklist = load_blocklist(DEFAULT_BLOCKLIST)
    details_index, _ = load_product_details_index(product_details_path)
    rows = load_all_csv_rows(csv_path)
    if not rows:
        print("CSV 为空，无需修复")
        return 0, 0

    wanted = {_product_key(p) for p in products_filter} if products_filter else None
    by_product: dict[str, list[dict]] = {}
    order: list[str] = []
    for row in rows:
        product = (row.get("产品") or "").strip()
        if not product:
            continue
        if wanted and _product_key(product) not in wanted:
            continue
        key = _product_key(product)
        if key not in by_product:
            by_product[key] = []
            order.append(key)
        by_product[key].append(dict(row))

    fixed_rows: list[dict] = []
    ok_count = 0
    bad_count = 0
    for key in order:
        product = by_product[key][0]["产品"]
        detail = lookup_product_detail(details_index, product)
        profile = infer_product_profile(product, detail)
        group = by_product[key]
        for i, row in enumerate(group):
            row["序号"] = i + 1
            for field in ("标题1", "描述1", "描述2"):
                row[field] = apply_local_replacements(row.get(field, ""))
            t, d1, d2 = repair_creative_fields(row, product, rules, profile=profile)
            t, d1, d2 = normalize_brace_quota(t, d1, d2, rules)
            t, d1, d2 = enforce_platform_limits(t, d1, d2)
            row["标题1"], row["描述1"], row["描述2"] = t, d1, d2
        _apply_batch_pitch_rules(group, product, rules, profile=profile)
        _ensure_unique_creatives(group, product, rules, profile)
        remain = _batch_uniqueness_issues(group)
        if remain:
            _ensure_unique_creatives(group, product, rules, profile)
        group_ok = sum(1 for row in group if not validate_pitch_format(row, product, rules))
        group_bad = len(group) - group_ok
        ok_count += group_ok
        bad_count += group_bad
        uniq_n = len(_batch_uniqueness_issues(group))
        extra = f"，去重问题 {uniq_n}" if uniq_n else ""
        fixed_rows.extend(group)
        print(f"  修复 {product}：{len(group)} 条（品类={profile.label}；校验通过 {group_ok}{extra}）")

    if wanted:
        keep = [r for r in rows if _product_key(r.get("产品", "")) not in wanted]
        out_rows = keep + fixed_rows
    else:
        out_rows = fixed_rows

    backup = csv_path.with_suffix(csv_path.suffix + ".bak")
    if csv_path.exists():
        backup.write_bytes(csv_path.read_bytes())
        print(f"已备份原文件 → {backup.name}")
    write_csv_rows(csv_path, out_rows)
    print(f"修复完成：{len(fixed_rows)} 条写入 {csv_path}；校验通过 {ok_count}，仍有问题 {bad_count}")
    return ok_count, bad_count


def _make_client() -> "OpenAI":
    load_dotenv(ROOT / ".env")
    if not (ROOT / ".env").exists():
        legacy = Path(r"d:\Desktop\浏览器-素材\创意\.env")
        if legacy.exists():
            load_dotenv(legacy)
    api_key = os.getenv("API_KEY") or os.getenv("OPENAI_API_KEY")
    base_url = os.getenv("BASE_URL") or os.getenv("OPENAI_BASE_URL")
    if not api_key:
        raise RuntimeError(
            "缺少 API_KEY：请把密钥放到 creatives/.env（可参考 .env.example）"
        )
    from openai import OpenAI

    return OpenAI(api_key=api_key, base_url=base_url or None)


def generate_for_products(
    products: list[str],
    output: Path | None = None,
    append: bool = True,
    product_details_path: Path | None = None,
) -> int:
    """供上线脚本调用：为指定产品生成创意并写入 creatives.csv。"""
    if not products:
        return 0
    output = Path(output or DEFAULT_OUTPUT)
    pitch = load_pitch(DEFAULT_PITCH)
    rules = parse_pitch_rules(pitch)
    blocklist = load_blocklist(DEFAULT_BLOCKLIST)
    details_index, _ = load_product_details_index(product_details_path)
    client = _make_client()
    model = os.getenv("MODEL", "deepseek-v4-flash")
    thinking = os.getenv("THINKING", "0").strip().lower() in {"1", "true", "on", "yes"}
    effort = os.getenv("REASONING_EFFORT", "high")

    if not (append and output.exists() and output.stat().st_size > 0):
        init_csv(output)

    total = 0
    existing = load_existing_products(output) if append else set()
    for product in products:
        if _product_key(product) in existing:
            print(f"跳过已有创意：{product}")
            continue
        print(f"正在生成创意：{product}")
        detail = lookup_product_detail(details_index, product)
        profile = infer_product_profile(product, detail)
        product_context = format_product_context(product, detail)
        filled = fill_pitch(pitch, product)
        prompt = build_prompt(filled, blocklist, rules, product_context=product_context)
        raw = call_model(
            client, model, prompt, reasoning_effort=effort, thinking=thinking
        )
        rows = normalize_creatives(extract_json_array(raw), product, count=rules.count)
        rows = sanitize_creatives(
            client,
            model,
            product,
            rows,
            blocklist,
            rules,
            reasoning_effort=effort,
            thinking=thinking,
            product_context=product_context,
            profile=profile,
        )
        append_csv(output, rows)
        existing.add(_product_key(product))
        total += len(rows)
        print(f"  ✓ {product} 写入 {len(rows)} 条")
    return total


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="批量生成 SEM 搜索广告创意并导出 CSV")
    parser.add_argument(
        "--products",
        type=Path,
        default=None,
        help="产品列表。默认用项目根目录 产品名.xlsx",
    )
    parser.add_argument(
        "--status",
        default=None,
        help="读产品库时按状态筛选（启用/禁用）；默认启用且上线次数=0；all=全部",
    )
    parser.add_argument("--pitch", type=Path, default=DEFAULT_PITCH, help="话术模板文件")
    parser.add_argument(
        "--product-details",
        type=Path,
        default=DEFAULT_PRODUCT_DETAILS,
        help="产品详情表（默认项目根目录 产品详情.xlsx）",
    )
    parser.add_argument("--blocklist", type=Path, default=DEFAULT_BLOCKLIST, help="违禁词列表文件")
    parser.add_argument("--output", type=Path, default=DEFAULT_OUTPUT, help="CSV 输出路径")
    parser.add_argument(
        "--model",
        default=os.getenv("MODEL", "deepseek-v4-flash"),
        help="模型名称",
    )
    parser.add_argument(
        "--reasoning-effort",
        default=os.getenv("REASONING_EFFORT", "high"),
        choices=["low", "high", "xhigh", "max"],
        help="DeepSeek 思考强度（默认 high）",
    )
    parser.add_argument(
        "--thinking",
        action="store_true",
        help="开启 DeepSeek 思考模式（默认关闭）",
    )
    parser.add_argument("--sleep", type=float, default=0.5, help="每个产品请求间隔（秒）")
    parser.add_argument(
        "--only-missing",
        action="store_true",
        help="只生成 CSV 里还没有的产品（默认就是这样，此参数保留兼容）",
    )
    parser.add_argument(
        "--append",
        action="store_true",
        help="追加到已有 CSV（默认就是这样，此参数保留兼容）",
    )
    parser.add_argument(
        "--regenerate",
        action="store_true",
        help="重新生成当前列表中的产品（先删 CSV 里对应行再写入，其它产品保留）",
    )
    parser.add_argument(
        "--product",
        action="append",
        default=[],
        metavar="NAME",
        help="只重新生成指定产品（先删 CSV 里对应行再写入），可重复指定多个",
    )
    parser.add_argument(
        "--overwrite",
        action="store_true",
        help="清空 creatives.csv 后重新生成；不加此参数绝不覆盖已有行",
    )
    parser.add_argument(
        "--fix-csv",
        action="store_true",
        help="不调用模型，按 pitch 规则本地修复已有 creatives.csv",
    )
    parser.add_argument("--dry-run", action="store_true", help="仅填充话术并打印，不调用模型")
    return parser.parse_args()


def resolve_products_path(args: argparse.Namespace) -> Path:
    if args.products is not None:
        return args.products
    return DEFAULT_PRODUCT_XLSX


def main() -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    if hasattr(sys.stderr, "reconfigure"):
        sys.stderr.reconfigure(encoding="utf-8")

    load_dotenv(ROOT / ".env")
    # 兼容：若本目录无 .env，尝试读原创意项目或用户自行放置的密钥
    if not (ROOT / ".env").exists():
        legacy = Path(r"d:\Desktop\浏览器-素材\创意\.env")
        if legacy.exists():
            load_dotenv(legacy)

    args = parse_args()

    if args.fix_csv:
        products_filter = list(dict.fromkeys(p.strip() for p in args.product if p.strip())) or None
        fix_csv_file(args.output, args.pitch, args.product_details, products_filter)
        return 0

    products_path = resolve_products_path(args)
    status = (args.status or "启用").strip()
    status_filter = None if status.lower() in {"all", "*", "全部"} else status
    max_upload_count = 0 if args.status is None else None
    if args.product:
        # 指定产品时不限状态，避免「已上线」后 --product 也读空
        catalog = load_products(products_path, status_filter=None)
        wanted = {_product_key(p) for p in args.product if p.strip()}
        products = [p for p in catalog if _product_key(p) in wanted]
        if not products:
            products = list(dict.fromkeys(p.strip() for p in args.product if p.strip()))
    else:
        try:
            products = load_products(
                products_path,
                status_filter=status_filter,
                max_upload_count=max_upload_count,
            )
        except ValueError as exc:
            print(exc)
            return 1
    pitch = load_pitch(args.pitch)
    rules = parse_pitch_rules(pitch)
    blocklist = load_blocklist(args.blocklist)
    details_index, details_count = load_product_details_index(args.product_details)

    env_thinking = os.getenv("THINKING", "0").strip().lower() in {"1", "true", "on", "yes"}
    thinking = args.thinking or env_thinking
    need_count = rules.count or 20
    # --product 默认重写指定产品；加 --only-missing 则只补缺不覆盖
    regen_products = bool(args.product) and not args.only_missing

    has_file = args.output.exists() and args.output.stat().st_size > 0
    if args.overwrite:
        append_mode = False
        print(f"覆盖模式：将清空后重写 {args.output}")
    elif args.regenerate or regen_products:
        append_mode = True
        keys = {_product_key(p) for p in products}
        removed = remove_products_from_csv(args.output, keys)
        if regen_products and not args.regenerate:
            print(
                f"指定产品：已删除 {len(keys)} 个产品的 {removed} 条旧创意，"
                f"待重新生成 {len(products)} 个"
            )
        else:
            print(f"重新生成模式：已删除 {len(keys)} 个产品的 {removed} 条旧创意，待生成 {len(products)} 个")
        if not products:
            print("没有指定产品。")
            return 0
    else:
        append_mode = True
        existing = load_existing_products(args.output)
        row_counts = load_product_row_counts(args.output)
        before = len(products)
        missing = [p for p in products if _product_key(p) not in existing]
        incomplete = [
            p
            for p in products
            if _product_key(p) in existing
            and row_counts.get(_product_key(p), 0) < need_count
        ]
        seen: set[str] = set()
        products = []
        for p in missing + incomplete:
            k = _product_key(p)
            if k in seen:
                continue
            seen.add(k)
            products.append(p)
        skipped = before - len(products)
        if incomplete and not missing:
            print(
                f"追加模式：{len(incomplete)} 个产品不足 {need_count} 条，待补全 {len(products)} 个"
            )
        elif skipped:
            print(f"追加模式：跳过已有 {skipped} 个，待补充 {len(products)} 个")
        if has_file and not products:
            print("启用且上线次数为 0 的产品均已生成完整创意。")
            print("若要继续，可尝试：")
            print("  --regenerate          按新话术重写首轮产品")
            print("  --product 产品名      只重写指定产品（如 --product 微信）")
            print("  --status all          生成其它状态的产品")
            return 0

    status_desc = (
        "全部状态"
        if status_filter is None
        else f"状态={status_filter}"
        + ("，上线次数=0" if max_upload_count == 0 else "")
    )
    print(f"产品来源：{products_path}（{status_desc}）")
    print(f"已读取 {len(products)} 个产品")
    print(f"话术模板：{args.pitch}")
    if details_count:
        print(f"产品详情：{args.product_details}（{details_count} 条，生成时会注入软件介绍）")
    elif args.product_details.exists():
        print(f"产品详情：{args.product_details}（未读到有效行）")
    else:
        print(f"产品详情：未找到 {args.product_details}，将仅根据产品名推断")
    print(f"违禁词 {len(blocklist)} 个")
    print(
        f"模型：{args.model} | 思考模式：{'开' if thinking else '关'}"
        + (f" | effort={args.reasoning_effort}" if thinking else "")
    )
    print(
        f"投放硬限制：标题≤{PLATFORM_TITLE_MAX} / 描述合计≤{PLATFORM_DESC_COMBINED_MAX}"
    )
    parsed = rules.summary_lines()
    if parsed:
        print("已从 pitch.txt 解析规则：")
        for line in parsed:
            print(f"  - {line}")
    else:
        print("警告：未能从 pitch.txt 解析出结构化规则，将仅依赖话术原文约束模型。")

    if args.dry_run:
        for product in products[:1]:
            detail = lookup_product_detail(details_index, product)
            product_context = format_product_context(product, detail)
            filled = fill_pitch(pitch, product)
            print("\n" + "=" * 60)
            print(f"【{product}】填充后的完整提示：\n")
            print(build_prompt(filled, blocklist, rules, product_context=product_context))
        return 0

    api_key = os.getenv("API_KEY") or os.getenv("OPENAI_API_KEY")
    base_url = os.getenv("BASE_URL") or os.getenv("OPENAI_BASE_URL")
    if not api_key:
        print(
            "错误：请在 creatives/.env 中配置 API_KEY（可参考 .env.example，"
            "或把原项目 .env 复制过来）",
            file=sys.stderr,
        )
        return 1

    try:
        from openai import OpenAI
    except ImportError:
        print("错误：请先安装依赖：pip install -r creatives/requirements.txt", file=sys.stderr)
        return 1

    client = OpenAI(api_key=api_key, base_url=base_url or None)
    if append_mode and args.output.exists() and args.output.stat().st_size > 0:
        print(f"输出文件：{args.output}（追加，不覆盖已有行）")
    else:
        init_csv(args.output)
        print(f"输出文件：{args.output}（新建，每完成一个产品立即写入）")
    total_rows = 0

    for idx, product in enumerate(products, start=1):
        print(f"\n[{idx}/{len(products)}] 正在为「{product}」生成创意...")
        detail = lookup_product_detail(details_index, product)
        profile = infer_product_profile(product, detail)
        product_context = format_product_context(product, detail)
        filled = fill_pitch(pitch, product)
        prompt = build_prompt(filled, blocklist, rules, product_context=product_context)

        try:
            raw = call_model(
                client,
                args.model,
                prompt,
                reasoning_effort=args.reasoning_effort,
                thinking=thinking,
            )
            items = extract_json_array(raw)
            rows = normalize_creatives(items, product, count=rules.count)
            rows = sanitize_creatives(
                client,
                args.model,
                product,
                rows,
                blocklist,
                rules,
                reasoning_effort=args.reasoning_effort,
                thinking=thinking,
                product_context=product_context,
                profile=profile,
            )
            failed = sum(1 for r in rows if validate_pitch_format(r, product, rules))
            uniq_issues = _batch_uniqueness_issues(rows)
            append_csv(args.output, rows)
            total_rows += len(rows)
            if failed or uniq_issues:
                extra = f"；其中 {failed} 条格式仍未完全达标" if failed else ""
                if uniq_issues:
                    extra += f"；去重未通过 {len(uniq_issues)} 项（{uniq_issues[0]}）"
                print(
                    f"  ✓ 已写入 CSV {len(rows)} 条（累计 {total_rows}{extra}）"
                )
            else:
                print(f"  ✓ 已写入 CSV {len(rows)} 条（累计 {total_rows}；格式校验全部通过）")
        except Exception as exc:
            print(f"  ✗ 失败：{exc}", file=sys.stderr)

        if idx < len(products) and args.sleep > 0:
            time.sleep(args.sleep)

    if total_rows == 0:
        print("没有成功生成任何创意。", file=sys.stderr)
        return 1

    print(f"\n完成：共 {total_rows} 条创意 → {args.output}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
