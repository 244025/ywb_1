# -*- coding: utf-8 -*-
"""
给已上线创意补「营销组件 → 1:1 图文」。

流程：投放管理创意列表 → 搜计划名 → 编辑
     → 核对品牌形象（信为扬）→ 点「全部组件」
     → 打开 1:1图文 → 点「+」→ 弹窗内 send_keys 上传 4 图 + 填文案 → 点弹窗「确定」
     → 左侧「提交关键词-创意」。（不修改已有标题/描述）

合成图：800×800；Logo 与文案居中叠放。
有搜狗前台爬到的同名 1v1（文案+本地图）就优先用；没有才走品类词包 + Logo 合成兜底。
短/长子链只在爬虫结果里入库，本脚本不上投放。

Logo：本项目 assets/logos/{产品}_logo.png → 联想商店 → 应用宝图标 → 文字徽章。

默认只处理 产品名.xlsx「1v1图文」列为「未上」的产品；提交成功后改为「已上」。

用法：
  python creatives_1v1.py --dry-run --limit 1
  python creatives_1v1.py --preview-images --product 谷歌浏览器
  python creatives_1v1.py
  python creatives_1v1.py --product 谷歌浏览器
  python creatives_1v1.py --skip-submit --product 谷歌浏览器
"""

from __future__ import annotations

import argparse
import csv
import importlib.util
import json
import re
import sys
import time
import urllib.parse
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont
from selenium.common.exceptions import TimeoutException, WebDriverException
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.remote.webelement import WebElement

from data_loader import (
    ONE_V_ONE_DONE_STATUS,
    ONE_V_ONE_PENDING_STATUSES,
    ensure_product_column,
    ensure_upload_count_column,
    flush_pending_product_status,
    load_config,
    load_product_list,
    mark_product_status,
    product_name_equal,
    same_product_name,
)

ROOT = Path(__file__).resolve().parent
CREATIVES_DIR = ROOT / "creatives"
PRODUCT_XLSX = ROOT / "产品名.xlsx"
CONFIG_XLSX = ROOT / "config.xlsx"
LOG_DIR = ROOT / "logs"
OUT_DIR = LOG_DIR / "1v1"
DONE_FILE = LOG_DIR / "1v1_done.json"

CANVAS = 800
# 2 倍绘制再缩小，文字和 Logo 边缘更利落
RENDER_SCALE = 2
SAFE_MARGIN = 48
LOGO_MAX = 620
STACK_GAP = 18
IMAGE_LIMIT = 1024 * 1024
FIELD_MIN, FIELD_MAX = 2, 8

BANNED = (
    "免费", "官方", "官网", "第一", "首选", "手机", "安卓", "苹果",
    "好用", "强大", "顶级", "顶尖", "绝对", "完全",
)

# 四张图底色：红 / 蓝 / 紫 / 橙（第 3 张不用深灰，避免看起来像没底色）
BG_COLORS = (
    (196, 48, 43),
    (32, 86, 168),
    (112, 42, 168),
    (214, 108, 28),
)

CATEGORY_PACKS: dict[str, list[tuple[str, list[str]]]] = {
    "chat_social": [
        ("电脑聊天", ["电脑聊天", "大屏消息"]),
        ("大屏沟通", ["大屏沟通", "消息同步"]),
        ("一键安装", ["一键安装", "电脑即用"]),
        ("Win稳定版", ["Win稳定版", "办公沟通"]),
    ],
    "cad_view": [
        ("专业看图", ["专业看图", "图纸秒开"]),
        ("快速出图", ["快速出图", "电脑看图"]),
        ("一键安装", ["一键安装", "打开DWG"]),
        ("Win看图版", ["Win看图版", "工程图纸"]),
    ],
    "remote": [
        ("远程桌面", ["远程桌面", "稳定连接"]),
        ("电脑远控", ["电脑远控", "大屏协作"]),
        ("一键安装", ["一键安装", "连上就用"]),
        ("Win稳定连", ["Win稳定连", "远程协助"]),
    ],
    "input_method": [
        ("电脑打字", ["电脑打字", "输入更顺"]),
        ("Win输入法", ["Win输入法", "桌面输入"]),
        ("一键安装", ["一键安装", "装好即打"]),
        ("大屏打字", ["大屏打字", "词库够用"]),
    ],
    "security_system": [
        ("电脑防护", ["电脑防护", "系统更稳"]),
        ("驱动匹配", ["驱动匹配", "运行流畅"]),
        ("一键安装", ["一键安装", "马上优化"]),
        ("Win稳定版", ["Win稳定版", "装好就用"]),
    ],
    "video_media": [
        ("电脑看片", ["电脑看片", "大屏播放"]),
        ("大屏畅看", ["大屏畅看", "画质更稳"]),
        ("一键安装", ["一键安装", "装好就播"]),
        ("Win播放版", ["Win播放版", "桌面影音"]),
    ],
    "merchant": [
        ("电脑接单", ["电脑接单", "大屏看单"]),
        ("店铺管理", ["店铺管理", "少漏单"]),
        ("一键安装", ["一键安装", "后台即开"]),
        ("Win经营版", ["Win经营版", "桌面管店"]),
    ],
    "education": [
        ("电脑上课", ["电脑上课", "大屏教学"]),
        ("桌面课堂", ["桌面课堂", "授课更稳"]),
        ("一键安装", ["一键安装", "马上开课"]),
        ("Win网课版", ["Win网课版", "稳定授课"]),
    ],
    "file_transfer": [
        ("电脑传文件", ["电脑传文件", "跨设备快"]),
        ("文件快传", ["文件快传", "桌面互传"]),
        ("一键安装", ["一键安装", "马上能传"]),
        ("Win传输版", ["Win传输版", "大文件稳"]),
    ],
    "browser_search": [
        ("极速下载", ["极速下载", "电脑一键装"]),
        ("电脑版安装", ["电脑版安装", "装好即用"]),
        ("一键装好", ["一键装好", "Win稳定跑"]),
        ("Win稳定版", ["Win稳定版", "大屏浏览"]),
    ],
    "reading": [
        ("电脑阅读", ["电脑阅读", "大屏看文"]),
        ("离线阅读", ["离线阅读", "章节连看"]),
        ("一键安装", ["一键安装", "马上开读"]),
        ("Win阅读版", ["Win阅读版", "桌面看书"]),
    ],
    "design": [
        ("电脑设计", ["电脑设计", "快速出方案"]),
        ("效果图渲染", ["效果图渲染", "出图更快"]),
        ("一键安装", ["一键安装", "马上开做"]),
        ("Win设计版", ["Win设计版", "桌面出图"]),
    ],
    "game": [
        ("电脑畅玩", ["电脑畅玩", "大屏开玩"]),
        ("Win游戏版", ["Win游戏版", "桌面开黑"]),
        ("一键安装", ["一键安装", "装好开玩"]),
        ("大屏畅玩", ["大屏畅玩", "运行更稳"]),
    ],
    "generic": [
        ("极速下载", ["极速下载", "电脑一键装"]),
        ("电脑版安装", ["电脑版安装", "装好即用"]),
        ("一键装好", ["一键装好", "Win稳定跑"]),
        ("Win稳定版", ["Win稳定版", "桌面即用"]),
    ],
}


def _load_auto():
    path = ROOT / "tencent_ads_auto_v1.0.py"
    spec = importlib.util.spec_from_file_location("tencent_ads_auto_v1", path)
    if spec is None or spec.loader is None:
        raise RuntimeError(f"无法加载 {path}")
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


auto = _load_auto()


def log(msg: str) -> None:
    auto.log(msg)


def _infer_profile(product: str):
    if str(CREATIVES_DIR) not in sys.path:
        sys.path.insert(0, str(CREATIVES_DIR))
    try:
        from generate_creatives import infer_product_profile  # noqa: WPS433
        return infer_product_profile(product)
    except Exception:
        return None


def _has_banned(text: str) -> bool:
    return any(w and w in (text or "") for w in BANNED)


def clip_field(text: str) -> str:
    t = re.sub(r"\s+", "", text or "")
    for w in BANNED:
        t = t.replace(w, "")
    t = t[:FIELD_MAX]
    if len(t) < FIELD_MIN:
        t = "立即下载"[:FIELD_MAX]
    return t


def build_copy_pack(product: str) -> list[dict]:
    profile = _infer_profile(product)
    cat = getattr(profile, "category", None) or "generic"
    rows = list(CATEGORY_PACKS.get(cat) or CATEGORY_PACKS["generic"])
    if getattr(profile, "forbidden_terms", None):
        forbidden = set(profile.forbidden_terms) | set(BANNED)
    else:
        forbidden = set(BANNED)

    out: list[dict] = []
    seen: set[str] = set()
    for field, lines in rows:
        field = clip_field(field)
        clean_lines = []
        for line in lines[:2]:
            s = re.sub(r"\s+", "", line)
            for w in forbidden:
                s = s.replace(w, "")
            if s:
                clean_lines.append(s[:8])
        if not clean_lines:
            clean_lines = [field]
        if field in seen:
            field = clip_field(field + "版")
            if field in seen:
                continue
        seen.add(field)
        out.append({"field": field, "lines": clean_lines, "category": cat})
        if len(out) >= 4:
            break
    while len(out) < 4:
        fallback = clip_field(("立即下载", "电脑安装", "一键安装", "Win版下载")[len(out)])
        out.append({"field": fallback, "lines": [fallback, "装好即用"], "category": cat})
    return out[:4]


def _load_font(size: int) -> ImageFont.ImageFont:
    for path in (
        r"C:\Windows\Fonts\msyhbd.ttc",
        r"C:\Windows\Fonts\msyh.ttc",
        r"C:\Windows\Fonts\simhei.ttf",
        r"C:\Windows\Fonts\simsun.ttc",
    ):
        try:
            return ImageFont.truetype(path, size=size)
        except OSError:
            continue
    return ImageFont.load_default()


def _fit_text(draw: ImageDraw.ImageDraw, text: str, max_w: int, start: int, min_size: int = 28):
    size = start
    while size >= min_size:
        font = _load_font(size)
        bbox = draw.textbbox((0, 0), text, font=font)
        if bbox[2] - bbox[0] <= max_w:
            return font
        size -= 4
    return _load_font(min_size)


def _resolve_logo(product: str) -> Path | None:
    """Logo 优先级：本地原图 → 联想商店 → 应用宝 → 卡片图。都没有则返回 None，由出图走文字徽章。"""
    try:
        from image_fallback import (
            IMAGE3_DIR,
            _safe_name,
            crawl_lenovo_logo_one,
            crawl_yyb_logo_one,
            find_lenovo_logo,
        )
    except Exception as exc:
        log(f"警告：无法导入 Logo 模块：{exc}")
        return None
    base = _safe_name(product)
    raw = IMAGE3_DIR / f"{base}_logo.png"
    if raw.exists() and raw.stat().st_size > 0:
        try:
            probe = Image.open(raw)
            probe.load()
            if min(probe.size) >= 32:
                return raw
        except Exception:
            pass

    hit = find_lenovo_logo(product)
    if hit is not None:
        return hit

    try:
        from spiders.lenovo_logo import fetch_product_logo
        log(f"联想商店抓 Logo：{product}")
        logo, reason = fetch_product_logo(product)
        if logo is not None:
            IMAGE3_DIR.mkdir(parents=True, exist_ok=True)
            frame = logo.frames[0].convert("RGBA")
            if min(frame.size) >= 32:
                frame.save(raw, "PNG")
                log(f"原图标已保存 {raw.name} {frame.size[0]}x{frame.size[1]}")
                return raw
        log(f"警告：联想 Logo 失败：{reason or product}")
    except Exception as exc:
        log(f"警告：联想 Logo 异常：{exc}")

    try:
        yyb = crawl_yyb_logo_one(product)
        if yyb is not None:
            log(f"应用宝 Logo：{yyb}")
            return yyb
    except Exception as exc:
        log(f"警告：应用宝 Logo 异常：{exc}")

    crawled = crawl_lenovo_logo_one(product)
    if crawled is not None:
        return crawled
    return find_lenovo_logo(product)


def _make_text_logo(product: str, side: int, bg: tuple[int, int, int]) -> Image.Image:
    """联想/应用宝都没有图标时的最后兜底：圆形文字徽章。"""
    badge = Image.new("RGBA", (side, side), (0, 0, 0, 0))
    draw = ImageDraw.Draw(badge)
    pad = max(8, side // 20)
    draw.ellipse((pad, pad, side - pad, side - pad), fill=(255, 255, 255, 235))
    short = re.sub(r"\s+", "", product or "")[:4] or "APP"
    ratio = 0.38 if len(short) <= 2 else 0.28 if len(short) == 3 else 0.22
    font = _load_font(max(24, int(side * ratio)))
    bbox = draw.textbbox((0, 0), short, font=font)
    tw, th = bbox[2] - bbox[0], bbox[3] - bbox[1]
    ink = tuple(max(0, int(c * 0.32)) for c in bg) + (255,)
    draw.text(
        ((side - tw) / 2, (side - th) / 2 - side * 0.02),
        short,
        fill=ink,
        font=font,
    )
    return badge


def _knockout_card_bg(logo: Image.Image) -> Image.Image:
    """把爬虫卡片白底抠掉，露出与文案相同的底色。"""
    logo = logo.convert("RGBA")
    pix = logo.load()
    w, h = logo.size
    if w < 4 or h < 4:
        return logo
    samples = [pix[1, 1], pix[w - 2, 1], pix[1, h - 2], pix[w - 2, h - 2]]
    avg = tuple(sum(c[i] for c in samples) // 4 for i in range(3))
    light_card = avg[0] > 220 and avg[1] > 220 and avg[2] > 220
    for y in range(h):
        for x in range(w):
            r, g, b, a = pix[x, y]
            if a < 8:
                continue
            near_white = r > 235 and g > 235 and b > 235
            near_corner = (
                light_card
                and abs(r - avg[0]) < 18
                and abs(g - avg[1]) < 18
                and abs(b - avg[2]) < 18
            )
            if near_white or near_corner:
                pix[x, y] = (r, g, b, 0)
    return logo


def _trim_alpha(logo: Image.Image) -> Image.Image:
    bbox = logo.getbbox()
    return logo.crop(bbox) if bbox else logo


def _crop_icon(logo: Image.Image) -> Image.Image:
    """去掉卡片里的黑色品名，只留彩色图标，方便放大。"""
    pix = logo.load()
    w, h = logo.size
    xs: list[int] = []
    ys: list[int] = []
    for y in range(h):
        for x in range(w):
            r, g, b, a = pix[x, y]
            if a < 40:
                continue
            if r < 55 and g < 55 and b < 55:
                continue
            if r > 240 and g > 240 and b > 240:
                continue
            xs.append(x)
            ys.append(y)
    if len(xs) < 30:
        return logo
    pad = max(6, int(min(w, h) * 0.03))
    box = (
        max(0, min(xs) - pad),
        max(0, min(ys) - pad),
        min(w, max(xs) + pad + 1),
        min(h, max(ys) + pad + 1),
    )
    cropped = logo.crop(box)
    return cropped if cropped.getbbox() else logo


def _load_logo_layer(logo_path: Path | None, max_side: int) -> Image.Image | None:
    if not logo_path or not Path(logo_path).exists():
        return None
    try:
        logo = Image.open(logo_path)
        logo.load()
        stem = Path(logo_path).stem
        if stem.endswith("_logo"):
            logo = _trim_alpha(logo.convert("RGBA"))
        else:
            logo = _crop_icon(_trim_alpha(_knockout_card_bg(logo)))
        w, h = logo.size
        if max(w, h) <= 0:
            return logo
        # thumbnail 只缩小不放大，原图 256 会一直偏小；这里按目标边长缩放
        scale = max_side / max(w, h)
        nw = max(1, int(round(w * scale)))
        nh = max(1, int(round(h * scale)))
        return logo.resize((nw, nh), Image.Resampling.LANCZOS)
    except Exception as exc:
        log(f"警告：Logo 读取失败，改用底色：{exc}")
        return None


def _measure_copy(
    lines: list[str], max_w: int, scale: int
) -> tuple[list[str], list, list[int], int]:
    work = CANVAS * scale
    probe = ImageDraw.Draw(Image.new("RGB", (work, work)))
    usable = [x for x in lines if x][:2] or ["立即下载"]
    fonts = []
    heights = []
    sizes = (86 * scale, 48 * scale) if len(usable) > 1 else (92 * scale,)
    for i, line in enumerate(usable):
        font = _fit_text(probe, line, max_w, sizes[min(i, len(sizes) - 1)], min_size=28 * scale)
        bbox = probe.textbbox((0, 0), line, font=font)
        fonts.append(font)
        heights.append(bbox[3] - bbox[1])
    gap = 16 * scale
    total_h = sum(heights) + gap * max(len(usable) - 1, 0)
    return usable, fonts, heights, total_h


def _draw_copy_at(
    canvas: Image.Image,
    usable: list[str],
    fonts: list,
    heights: list[int],
    top: int,
    scale: int,
) -> None:
    draw = ImageDraw.Draw(canvas)
    y = top
    gap = 16 * scale
    stroke = max(2, 3 * scale)
    for i, line in enumerate(usable):
        font = fonts[i]
        bbox = draw.textbbox((0, 0), line, font=font)
        tw = bbox[2] - bbox[0]
        x = (canvas.width - tw) // 2
        for dx in range(-stroke, stroke + 1):
            for dy in range(-stroke, stroke + 1):
                if dx == 0 and dy == 0:
                    continue
                if dx * dx + dy * dy > stroke * stroke:
                    continue
                draw.text((x + dx, y + dy), line, fill=(0, 0, 0), font=font)
        draw.text((x, y), line, fill=(255, 255, 255), font=font)
        y += heights[i] + gap


def compose_one(
    product: str,
    logo_path: Path | None,
    lines: list[str],
    bg: tuple[int, int, int],
    dest: Path,
) -> Path:
    s = RENDER_SCALE
    work = CANVAS * s
    margin = SAFE_MARGIN * s
    gap = STACK_GAP * s
    canvas = Image.new("RGB", (work, work), bg)
    inner = work - margin * 2
    usable, fonts, heights, text_h = _measure_copy(lines, inner, s)
    logo_budget = max(220 * s, inner - text_h - gap)
    logo_side = min(LOGO_MAX * s, logo_budget)
    logo = _load_logo_layer(logo_path, logo_side)
    if logo is None:
        logo = _make_text_logo(product, logo_side, bg)
        log(f"无 Logo，使用文字徽章：{product}")
    logo_h = logo.height if logo is not None else 0
    stack_h = logo_h + (gap if logo_h and text_h else 0) + text_h
    top = max(margin, (work - stack_h) // 2)
    if top + stack_h > work - margin:
        top = work - margin - stack_h
    y = top
    if logo is not None:
        lx = (work - logo.width) // 2
        # 先铺到底色板上再贴，避免透明边发糊
        plate = Image.new("RGBA", (work, work), bg + (255,))
        plate.paste(logo, (lx, y), logo)
        canvas.paste(plate.convert("RGB"), (0, 0))
        y += logo_h + gap
    _draw_copy_at(canvas, usable, fonts, heights, y, s)
    canvas = canvas.resize((CANVAS, CANVAS), Image.Resampling.LANCZOS)
    dest.parent.mkdir(parents=True, exist_ok=True)
    quality = 95
    while quality >= 50:
        canvas.save(dest, "JPEG", quality=quality, optimize=True, subsampling=0)
        if dest.stat().st_size <= IMAGE_LIMIT:
            return dest
        quality -= 5
    canvas.save(dest, "JPEG", quality=50, optimize=True)
    return dest


def generate_four_images(product: str, out_dir: Path | None = None) -> list[tuple[Path, str]]:
    packs = build_copy_pack(product)
    logo = _resolve_logo(product)
    if logo:
        log(f"使用 Logo：{logo}")
    else:
        log(f"警告：{product} 本地/联想/应用宝均无 Logo，出图走文字徽章")
    folder = out_dir or (OUT_DIR / re.sub(r'[\\/:*?"<>|\s]+', "_", product).strip("_"))
    folder.mkdir(parents=True, exist_ok=True)
    results: list[tuple[Path, str]] = []
    for i, pack in enumerate(packs):
        dest = folder / f"{i + 1:02d}.jpg"
        compose_one(product, logo, pack["lines"], BG_COLORS[i], dest)
        log(
            f"已生成 1:1 图 {i + 1}：{dest.name}  "
            f"{dest.stat().st_size // 1024}KB  文案={pack['field']}  图字={' / '.join(pack['lines'])}"
        )
        results.append((dest, pack["field"]))
    return results


CRAWL_OUT = ROOT / "spiders" / "output"


def load_crawled_1v1(product: str) -> list[tuple[Path, str]]:
    """读最近一次搜狗前台爬取里、同名且已落盘的 1v1 图文。优先 MySQL，没有再读 CSV。"""
    try:
        from spiders.mysql_store import fetch_usable_1v1, load_mysql_config

        cfg = load_mysql_config()
        if cfg:
            pairs = fetch_usable_1v1(product, cfg)
            if pairs:
                return [(path, clip_field(text)) for path, text in pairs[:4]]
    except Exception:
        pass
    if not CRAWL_OUT.exists():
        return []
    files = sorted(
        CRAWL_OUT.glob("sogou_ads_*_1v1.csv"),
        key=lambda p: p.stat().st_mtime,
        reverse=True,
    )
    pairs: list[tuple[Path, str]] = []
    seen: set[str] = set()
    for path in files[:30]:
        got = 0
        try:
            with path.open(encoding="utf-8-sig", newline="") as f:
                rows = list(csv.DictReader(f))
        except OSError:
            continue
        for row in rows:
            if not same_product_name(product, row.get("产品名") or ""):
                continue
            if row.get("可用物料") == "否" or row.get("同名") == "否":
                continue
            local_raw = str(row.get("本地图片") or "").strip()
            local = Path(local_raw)
            text = clip_field(row.get("1v1文案") or "")
            if not local_raw or not local.exists() or not text:
                continue
            key = str(local.resolve())
            if key in seen:
                continue
            seen.add(key)
            pairs.append((local, text))
            got += 1
            if len(pairs) >= 4:
                return pairs
        if got:
            break
    return pairs


def resolve_four_images(product: str, out_dir: Path | None = None) -> list[tuple[Path, str]]:
    """前台有 1v1 就用前台图；没有或不足 4 张时用 Logo 合成补齐。"""
    crawled = load_crawled_1v1(product)
    if not crawled:
        log("前台无 1v1 图文，使用 Logo 合成兜底")
        return generate_four_images(product, out_dir=out_dir)
    log(f"使用前台 1v1：{len(crawled)} 组")
    pairs = list(crawled[:4])
    if len(pairs) >= 4:
        return pairs
    log(f"前台 1v1 不足 4 组，用合成补齐")
    generated = generate_four_images(product, out_dir=out_dir)
    used = {clip_field(text) for _, text in pairs}
    for path, field in generated:
        if len(pairs) >= 4:
            break
        text = field if field not in used else clip_field(field + "版")
        if text in used:
            continue
        pairs.append((path, text))
        used.add(text)
    if len(pairs) < 4:
        for path, field in generated:
            if len(pairs) >= 4:
                break
            pairs.append((path, field))
    return pairs[:4]


def _lookup_config(config_rows: list[dict[str, str]], product: str) -> dict[str, str] | None:
    for row in config_rows:
        if product_name_equal(row.get("产品名") or "", product):
            return row
    cand = [
        r for r in config_rows if same_product_name(product, r.get("产品名") or "")
    ]
    if len(cand) == 1:
        return cand[0]
    if cand:
        return min(cand, key=lambda r: abs(len(r.get("产品名") or "") - len(product)))
    return None


def build_jobs(names: list[str]) -> list[dict]:
    config_rows = load_config(CONFIG_XLSX)
    jobs: list[dict] = []
    for name in names:
        cfg = _lookup_config(config_rows, name)
        if cfg is None:
            log(f"跳过 {name}：config.xlsx 中找不到")
            continue
        plan = (cfg.get("计划") or "").strip() or f"{name}-cpc-1"
        jobs.append({"产品名": name, "计划": plan})
    return jobs


def load_done() -> set[str]:
    if not DONE_FILE.exists():
        return set()
    try:
        data = json.loads(DONE_FILE.read_text(encoding="utf-8"))
        return set(data if isinstance(data, list) else [])
    except Exception:
        return set()


def mark_done(plan: str) -> None:
    done = load_done()
    done.add(plan)
    LOG_DIR.mkdir(parents=True, exist_ok=True)
    DONE_FILE.write_text(json.dumps(sorted(done), ensure_ascii=False, indent=2), encoding="utf-8")


def mark_1v1_excel_done(product: str) -> None:
    """上线成功后：产品名表「1v1图文」未上 → 已上。"""
    try:
        changed = mark_product_status(
            PRODUCT_XLSX,
            product,
            new_status=ONE_V_ONE_DONE_STATUS,
            from_status=None,
            column="1v1图文",
            from_statuses=ONE_V_ONE_PENDING_STATUSES,
        )
        if changed:
            log(f"产品名表 1v1图文已更新：{product} 未上 → {ONE_V_ONE_DONE_STATUS}")
        else:
            log(f"产品名表 1v1图文未改（可能已是已上或不在表中）：{product}")
    except PermissionError:
        log(
            f"警告：更新 1v1图文 失败，"
            f"已记入待写队列：{product}"
        )
    except Exception as exc:
        log(f"警告：更新 1v1图文 失败：{product}：{exc}")


def creative_list_url() -> str:
    """投放管理 · 竞价推广 · 创意列表（腾讯营销 - 投放管理 - 推广.html）。"""
    uid = auto.ACCOUNT_ID
    query = '{"operation_status":["CALCULATE_STATUS_EXCLUDE_DEL"],"created_time":-29}'
    return (
        f"https://ad.qq.com/atlas/{uid}/admanage/index"
        f"?type=search_v3&tab=dynamic_creative&query={urllib.parse.quote(query)}"
    )


def _creative_search_box(driver):
    for css in (
        'input[placeholder*="创意名称/ID"]',
        'input[placeholder*="创意名称"]',
    ):
        for el in driver.find_elements(By.CSS_SELECTOR, css):
            if _visible(el):
                return el
    return None


def wait_creative_list(driver, timeout: float = 22) -> None:
    end = time.time() + timeout
    while time.time() < end:
        if _creative_search_box(driver) is not None:
            return
        time.sleep(0.3)
    auto.screenshot(driver, "1v1_not_creative_list")
    raise TimeoutException(
        "未进入投放管理创意列表（需要搜索框「创意名称/ID」）。"
        f" 当前 {driver.current_url or ''}"
    )


def open_creative_list(driver) -> None:
    url = creative_list_url()
    log(f"打开投放管理-创意列表：{url}")
    auto.safe_navigate(driver, url)
    time.sleep(1.0)
    cur = driver.current_url or ""
    if "sso.e.qq.com" in cur or "login" in cur:
        return
    if "tab=adgroup" in cur or "tab=campaign" in cur:
        log("当前不在创意 Tab，重新打开创意列表")
        auto.safe_navigate(driver, url)
        time.sleep(1.0)
    wait_creative_list(driver)
    auto.remember_main_window(driver)


def ensure_session(driver, login_timeout: int):
    """先打开投放管理创意页；未登录再等扫码，登录后再回到该页。"""
    try:
        open_creative_list(driver)
    except Exception:
        pass
    cur = ""
    try:
        cur = driver.current_url or ""
    except WebDriverException:
        cur = ""
    if auto.is_logged_in(driver) and _creative_search_box(driver) is not None:
        log("已在投放管理创意列表，沿用登录态")
        auto.remember_main_window(driver)
        return driver
    if "sso.e.qq.com" in cur or "login" in cur or not auto.is_logged_in(driver):
        log("需要登录，打开登录页")
        try:
            auto.safe_navigate(driver, auto.LOGIN_URL)
        except WebDriverException:
            auto.safe_navigate(driver, "https://ad.qq.com/")
        if not auto.is_logged_in(driver):
            auto.wait_for_login(driver, login_timeout)
        auto.remember_main_window(driver)
    open_creative_list(driver)
    return driver


def _visible(el: WebElement) -> bool:
    try:
        return el.is_displayed()
    except WebDriverException:
        return False


def search_creative(driver, plan: str) -> None:
    if _creative_search_box(driver) is None:
        open_creative_list(driver)
    box = _creative_search_box(driver)
    if box is None:
        auto.screenshot(driver, "1v1_no_search")
        raise TimeoutException("找不到创意搜索框「创意名称/ID」，当前不在投放管理创意列表")
    auto.human_click(driver, box)
    auto.fill_react_value(driver, box, plan)
    try:
        box.send_keys(Keys.ENTER)
    except WebDriverException:
        pass
    log(f"已搜索创意：{plan}")
    end = time.time() + 12
    while time.time() < end:
        if _find_edit_link(driver, plan) is not None:
            return
        time.sleep(0.35)


def _find_edit_link(driver, plan: str):
    """投放管理操作列「编辑」：a[data-operation=dc-update]。"""
    selectors = (
        'a[data-operation="dc-update"]',
        'a[data-hottag="Click.Function.worktable.ad.action.edit"]',
        'a[data-hottag*="ad.action.edit"]',
    )
    links = []
    for css in selectors:
        links.extend(driver.find_elements(By.CSS_SELECTOR, css))
    seen = set()
    chosen = None
    fallback = None
    for a in links:
        try:
            href = a.get_attribute("href") or ""
        except WebDriverException:
            continue
        key = href or id(a)
        if key in seen:
            continue
        seen.add(key)
        if "search-creatives-update" not in href and "dc-update" not in (a.get_attribute("data-operation") or ""):
            continue
        row_text = href
        try:
            row = a.find_element(By.XPATH, "./ancestor::tr[1]")
            row_text = (row.text or "") + " " + href
        except WebDriverException:
            pass
        if not fallback:
            fallback = a
        if plan and plan in row_text:
            return a
        chosen = a
    return chosen or fallback


def open_edit_page(driver, plan: str) -> None:
    end = time.time() + 18
    href = ""
    while time.time() < end:
        el = _find_edit_link(driver, plan)
        if el is not None:
            href = el.get_attribute("href") or ""
            if href:
                break
        time.sleep(0.35)
    if not href:
        auto.screenshot(driver, "1v1_no_edit")
        raise TimeoutException(f"搜索后找不到操作列「编辑」：{plan}")
    url = auto.normalize_qq_url(href)
    if "search-creatives-add" in url and "search-creatives-update" not in url:
        auto.screenshot(driver, "1v1_wrong_edit_href")
        raise TimeoutException(f"编辑链接不是 update 页：{url}")
    log(f"打开编辑页：{url}")
    auto.safe_navigate(driver, url)
    end = time.time() + 22
    while time.time() < end:
        cur = driver.current_url or ""
        if "search-creatives-add" in cur and "search-creatives-update" not in cur:
            log(f"被跳到新建页，拉回编辑页：{url}")
            auto.safe_navigate(driver, url)
            time.sleep(0.8)
            continue
        if "search-creatives-update" in cur:
            time.sleep(0.8)
            return
        if auto.page_has_text(driver, "营销组件") or auto.page_has_text(driver, "提交关键词-创意"):
            time.sleep(0.6)
            return
        time.sleep(0.3)
    auto.screenshot(driver, "1v1_edit_not_ready")
    raise TimeoutException("创意编辑页未加载")


def already_has_1v1(driver) -> bool:
    """侧栏/工作区已有 1 组 1:1 图文（平台最多 1 组，不能再点 +）。"""
    try:
        return bool(
            driver.execute_script(
                """
                const vis = (el) => el && el.offsetParent !== null && el.getClientRects().length > 0;
                if (on && preview.length >= 1) return true;
                return false;
                  if (!vis(el)) continue;
                  const t = (el.innerText || '');
                  if (!t.includes('1:1图文') && !t.includes('1:1 图文')) continue;
                  const imgs = el.querySelectorAll(
                    'img.odc-figure-img, .odc-figure.has-src, .odc-figure img'
                  );
                  if (imgs.length >= 1) return true;
                }

                const preview = document.querySelectorAll(
                  '.x-comp-preview-image_text_list img, '
                  + '.x-comp-preview-image_text_list .odc-figure.has-src, '
                  + '.x-comp-preview-image_text_list .odc-figure-img'
                );
                if (preview.length >= 1) return true;

                const card = document.querySelector(
                  '[data-hottag="marketingOverview.Item.image_text_list"]'
                );
                const sw = card && card.querySelector('label.spaui-switch');
                const on = !!(sw && sw.getAttribute('aria-checked') === 'true');
                if (on && preview.length >= 1) return true;
                return false;
                """
            )
        )
    except WebDriverException:
        return False


def _dismiss_brand_dialog(driver) -> None:
    """关掉误开的「新建品牌形象」弹窗，避免挡住营销组件。"""
    try:
        driver.execute_script(
            """
            const dialogs = Array.from(document.querySelectorAll(
              '.spaui-dialog, .spaui-modal, .spaui-drawer'
            ));
            for (const dlg of dialogs) {
              if (!dlg.getClientRects().length) continue;
              const t = ((dlg.innerText || '') + '');
              if (!(t.includes('品牌形象') || t.includes('品牌头像') || t.includes('品牌名称'))) continue;
              const cancel = Array.from(dlg.querySelectorAll('button, a'))
                .find(b => ((b.innerText || '').trim() === '取消'));
              if (cancel) { cancel.click(); return true; }
              const close = dlg.querySelector('.spaui-dialog-close, .spaui-modal-close');
              if (close) { close.click(); return true; }
            }
            return false;
            """
        )
        time.sleep(0.4)
    except WebDriverException:
        pass


def _click_sidebar_label(driver, label: str) -> bool:
    """只点子链导航项，避免点到中间区其它同名按钮。"""
    for el in driver.find_elements(By.CSS_SELECTOR, "div.x-anchor-item, .x-anchor-key, .x-anchor-val"):
        try:
            if not _visible(el):
                continue
            text = (el.text or "").replace(" ", "")
            if label.replace(" ", "") not in text:
                continue
            auto.human_click(driver, el)
            return True
        except WebDriverException:
            continue
    return False


def click_all_components(driver) -> None:
    """点营销组件行右侧小按钮：a.spaui-button-text「全部组件」。"""
    _dismiss_brand_dialog(driver)
    end = time.time() + 12
    while time.time() < end:
        _dismiss_brand_dialog(driver)
        hit = False
        try:
            hit = bool(
                driver.execute_script(
                    """
                    const labels = ['全部组件', '全领域组件'];
                    const nodes = Array.from(document.querySelectorAll(
                      'a.spaui-button-text.is-compound, a.x-btn-theme1, a.spaui-button-sm.with-icon'
                    ));
                    const btn = nodes.find((el) => {
                      const t = ((el.innerText || el.textContent || '') + '').replace(/\\s+/g, '');
                      const r = el.getClientRects();
                      return r.length > 0 && labels.some((k) => t.includes(k));
                    });
                    if (!btn) return false;
                    btn.scrollIntoView({block: 'center'});
                    btn.click();
                    return true;
                    """
                )
            )
        except WebDriverException:
            hit = False
        if hit:
            log("已点击：全部组件")
            time.sleep(0.8)
            return
        # 退一步：在「营销组件」这一行里找按钮
        for item in driver.find_elements(By.CSS_SELECTOR, "div.x-anchor-item"):
            try:
                if not _visible(item) or "营销组件" not in (item.text or ""):
                    continue
                for a in item.find_elements(By.CSS_SELECTOR, "a.spaui-button, a.x-btn-theme1"):
                    t = ((a.text or "") + "").replace(" ", "")
                    if "全部组件" in t or "全领域组件" in t:
                        auto.js_click(driver, a)
                        log("已点击：全部组件")
                        time.sleep(0.8)
                        return
            except WebDriverException:
                continue
        time.sleep(0.3)
    auto.screenshot(driver, "1v1_no_all_components")
    raise TimeoutException("找不到营销组件右侧「全部组件」按钮")


def enable_1v1_card(driver) -> None:
    end = time.time() + 12
    while time.time() < end:
        cards = driver.find_elements(
            By.CSS_SELECTOR,
            '[data-hottag="marketingOverview.Item.image_text_list"]',
        )
        for card in cards:
            try:
                if not _visible(card):
                    continue
                auto.human_click(driver, card)
                time.sleep(0.35)
                sw = None
                for node in card.find_elements(By.CSS_SELECTOR, "label.spaui-switch"):
                    if _visible(node):
                        sw = node
                        break
                if sw is not None and (sw.get_attribute("aria-checked") or "") != "true":
                    auto.human_click(driver, sw)
                    time.sleep(0.4)
                log("已打开：1:1图文")
                return
            except WebDriverException:
                continue
        time.sleep(0.3)
    auto.screenshot(driver, "1v1_no_card")
    raise TimeoutException("找不到「1:1图文」组件卡片")


def open_1v1_workspace(driver) -> None:
    auto.click_sidebar_item(driver, "1:1图文")
    time.sleep(0.6)


def _1v1_selected_group_count(driver) -> int:
    """读工作区标题「1:1 图文 (4/1)」里的已选组数。"""
    try:
        return int(
            driver.execute_script(
                """
                const body = ((document.body && document.body.innerText) || '');
                const m = body.match(/1:1\\s*图文\\s*\\(\\s*(\\d+)\\s*\\/\\s*\\d+/);
                return m ? parseInt(m[1], 10) : 0;
                """
            )
            or 0
        )
    except WebDriverException:
        return 0


def ensure_single_1v1_group(driver) -> None:
    """平台最多 1 组。创建成功后若变成 (4/1)，取消中间素材库多选，只留 1 组。"""
    open_1v1_workspace(driver)
    n = _1v1_selected_group_count(driver)
    if n <= 1:
        log(f"1:1 图文已选 {n} 组")
        return
    log(f"1:1 图文当前选中 {n} 组（上限 1），正在取消多余选中…")
    end = time.time() + 12
    while time.time() < end:
        n = _1v1_selected_group_count(driver)
        if n <= 1:
            log("已只保留 1 组 1:1 图文")
            return
        hit = driver.execute_script(
            """
            const vis = (el) => el && el.offsetParent !== null && el.getClientRects().length > 0;
            const inPop = (el) => !!el.closest(
              '.x-elem-create-pop, .x-elem-create-pop-wrap, .x-elem-create-pop-foot'
            );
            const inSide = (el) => !!el.closest('.x-anchor-item, .x-left-card, .x-left');
            const checked = Array.from(document.querySelectorAll(
              '.x-checkable-div.checked, .x-checkable-product-item.checked, '
              + '.x-checkable.checked, [class*="checkable"][class*="checked"]'
            )).filter((el) => vis(el) && !inPop(el) && !inSide(el));
            if (checked.length > 1) {
              checked[checked.length - 1].click();
              return 'uncheck';
            }
            const marks = Array.from(document.querySelectorAll(
              '.spaui-checkbox-indicator, .x-checkable-mark'
            )).filter((el) => {
              if (!vis(el) || inPop(el) || inSide(el)) return false;
              const card = el.closest('.x-checkable-div, .x-checkable, [class*="checkable"]');
              const cls = ((card && card.className) || '') + ' ' + (el.className || '');
              return /checked|active|selected/.test(cls);
            });
            if (marks.length > 1) {
              marks[marks.length - 1].click();
              return 'uncheck-mark';
            }
            return '';
            """
        )
        if not hit:
            break
        time.sleep(0.45)
    n = _1v1_selected_group_count(driver)
    if n > 1:
        auto.screenshot(driver, "1v1_too_many_groups")
        raise TimeoutException(f"1:1 图文仍选中 {n} 组（上限 1），请在「选择已有组件」里只勾 1 个")
    log("已只保留 1 组 1:1 图文")


def click_add_component(driver) -> None:
    end = time.time() + 10
    while time.time() < end:
        for el in driver.find_elements(
            By.CSS_SELECTOR,
            'button[data-hottag*="shortSubLink.addComponent"], button.x-elem-add-btn',
        ):
            try:
                if _visible(el):
                    auto.human_click(driver, el)
                    log("已点击：添加 1:1 图文")
                    time.sleep(0.9)
                    return
            except WebDriverException:
                continue
        time.sleep(0.3)
    auto.screenshot(driver, "1v1_no_add")
    raise TimeoutException("找不到 1:1 图文「+」按钮")


def _wait_upload_idle(driver) -> None:
    """先等「上传中」出现，再等到文案消失；没出现也不立刻往下走。"""
    start = time.time()
    saw_busy = False
    while time.time() - start < 8:
        if auto.page_has_text(driver, "上传中") or auto.page_has_text(driver, "正在上传"):
            saw_busy = True
            break
        time.sleep(0.25)
    end = time.time() + (18 if saw_busy else 4)
    while time.time() < end:
        if auto.page_has_text(driver, "上传中") or auto.page_has_text(driver, "正在上传"):
            time.sleep(0.35)
            continue
        break
    time.sleep(0.4)


def _click_media_confirm(driver) -> None:
    """只点素材库弹窗的确定，绝不碰 1:1 新建图文层。"""
    try:
        hit = driver.execute_script(
            """
            const vis = (el) => el && el.offsetParent !== null && el.getClientRects().length > 0;
            const inCreatePop = (el) => !!el.closest(
              '.x-elem-create-pop-wrap, .x-elem-create-pop, .x-elem-create-pop-foot'
            );
            const dialogs = Array.from(document.querySelectorAll(
              '.spaui-dialog, .spaui-modal, .spaui-drawer'
            ));
            for (const dlg of dialogs) {
              if (!vis(dlg) || inCreatePop(dlg)) continue;
              const t = ((dlg.innerText || '') + '');
              if (t.includes('请输入文案') || t.includes('新建图文')) continue;
              if (!(t.includes('素材') || t.includes('图片库') || t.includes('上传成功'))) continue;
              const btn = Array.from(dlg.querySelectorAll('button.spaui-button-primary'))
                .find(b => {
                  const x = ((b.innerText || '').trim());
                  return x === '确定' || x === '确认';
                });
              if (btn && !btn.disabled) { btn.click(); return true; }
            }
            return false;
            """
        )
        if hit:
            time.sleep(0.45)
    except WebDriverException:
        pass



def _flush_1v1_inputs(driver) -> None:
    """提交前刷新 React 校验，避免「确定」仍处于禁用或点了无效。"""
    try:
        driver.execute_script(
            """
            const flush = (el) => {
              if (!el || !el.offsetParent) return;
              el.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertText' }));
              el.dispatchEvent(new Event('change', { bubbles: true }));
              el.dispatchEvent(new FocusEvent('focusout', { bubbles: true }));
              el.blur();
            };
            document.querySelectorAll(
              '.x-elem-create-pop input[placeholder*="请输入文案"], '
              + '.x-elem-create-pop div.meta-input[contenteditable="true"]'
            ).forEach(flush);
            """
        )
        time.sleep(0.35)
    except WebDriverException:
        pass


def _1v1_create_pop_open(driver) -> bool:
    try:
        return bool(
            driver.execute_script(
                """
                const vis = (el) => el && el.offsetParent !== null && el.getClientRects().length > 0;
                const pop = document.querySelector('.x-elem-create-pop-wrap, .x-elem-create-pop');
                if (pop && vis(pop)) return true;
                const foot = document.querySelector('.x-elem-create-pop-foot');
                return !!(foot && vis(foot));
                """
            )
        )
    except WebDriverException:
        return False


def _1v1_saved_in_workspace(driver) -> bool:
    """弹窗关闭后，1:1 区应出现已保存的图文条目。"""
    try:
        return bool(
            driver.execute_script(
                """
                const body = ((document.body && document.body.innerText) || '');
                const previews = document.querySelectorAll(
                  '.x-comp-preview-image_text_list img, '
                  + '.x-comp-preview-image_text_list .odc-figure.has-src, '
                  + '.x-comp-preview-image_text_list .odc-figure img'
                );
                const filled = Array.from(document.querySelectorAll(
                  'input[placeholder*="请输入文案"]'
                )).filter(el => (el.value || '').trim().length >= 2).length;
                const countHint = /1:1图文\\s*\\(\\s*[1-9]/.test(body);
                return previews.length >= 1 || filled >= 4 || countHint;
                """
            )
        )
    except WebDriverException:
        return False


def _scroll_1v1_pop_footer(driver) -> None:
    try:
        driver.execute_script(
            """
            const body = document.querySelector('.x-elem-create-pop-body');
            if (body) body.scrollTop = body.scrollHeight;
            const foot = document.querySelector('.x-elem-create-pop-foot');
            if (foot) foot.scrollIntoView({ block: 'end', inline: 'nearest' });
            """
        )
        time.sleep(0.25)
    except WebDriverException:
        pass


def _1v1_pop_foot_visible(driver) -> bool:
    try:
        return bool(
            driver.execute_script(
                """
                const foot = document.querySelector('.x-elem-create-pop-foot');
                if (!foot) return false;
                const r = foot.getBoundingClientRect();
                return r.width > 8 && r.height > 8 && foot.offsetParent !== null;
                """
            )
        )
    except WebDriverException:
        return False


def _click_1v1_pop_confirm_js(driver) -> bool:
    """直接点 footer 里 width:180px 的蓝色「确定」。"""
    _scroll_1v1_pop_footer(driver)
    try:
        return bool(
            driver.execute_script(
                """
                const vis = (el) => {
                  if (!el) return false;
                  const r = el.getBoundingClientRect();
                  return r.width > 8 && r.height > 8;
                };
                const foot = document.querySelector('.x-elem-create-pop-foot');
                if (!foot || !vis(foot)) return false;
                const box = foot.querySelector('.x-elem-create-pop-btns') || foot;
                let btn = box.querySelector('button.spaui-button-primary.spaui-button-round');
                if (!btn) {
                  btn = Array.from(box.querySelectorAll('button.spaui-button-primary'))
                    .find((b) => ((b.innerText || '').replace(/\\s+/g, '') === '确定'));
                }
                if (!btn) {
                  btn = Array.from(box.querySelectorAll('button'))
                    .find((b) => ((b.innerText || '').replace(/\\s+/g, '') === '确定'));
                }
                if (!btn || !vis(btn) || btn.disabled) return false;
                btn.focus();
                const r = btn.getBoundingClientRect();
                const opts = {
                  bubbles: true, cancelable: true, view: window,
                  clientX: r.left + r.width / 2, clientY: r.top + r.height / 2,
                };
                ['pointerdown', 'mousedown', 'mouseup', 'click'].forEach((t) => {
                  btn.dispatchEvent(new MouseEvent(t, opts));
                });
                if (typeof btn.click === 'function') btn.click();
                return true;
                """
            )
        )
    except WebDriverException:
        return False


def _find_1v1_pop_confirm_el(driver) -> WebElement | None | str:
    """定位新建图文弹层底部 .x-elem-create-pop-foot 里的蓝色「确定」。"""
    selectors = (
        ".x-elem-create-pop-foot .x-elem-create-pop-btns button.spaui-button-primary.spaui-button-round",
        ".x-elem-create-pop-foot .x-elem-create-pop-btns button.spaui-button-primary",
        "div.x-elem-create-pop-foot button.spaui-button-primary",
    )
    for css in selectors:
        for el in driver.find_elements(By.CSS_SELECTOR, css):
            try:
                if not _visible(el):
                    continue
                t = re.sub(r"\s+", "", (el.text or "").strip())
                if t != "确定":
                    continue
                cls = el.get_attribute("class") or ""
                if el.get_attribute("disabled") or "disabled" in cls or "is-disabled" in cls:
                    return "disabled"
                return el
            except WebDriverException:
                continue
    try:
        return driver.execute_script(
            """
            const vis = (el) => el && el.offsetParent !== null && el.getClientRects().length > 0;
            const foot = document.querySelector('.x-elem-create-pop-foot');
            if (!foot || !vis(foot)) return null;
            const btns = foot.querySelector('.x-elem-create-pop-btns') || foot;
            const btn = Array.from(
              btns.querySelectorAll('button.spaui-button-primary.spaui-button-round, button.spaui-button-primary')
            ).find((b) => ((b.innerText || '').replace(/\\s+/g, '') === '确定'));
            if (!btn || !vis(btn)) return null;
            const cls = btn.className || '';
            if (btn.disabled || cls.includes('disabled') || cls.includes('is-disabled')) {
              return 'disabled';
            }
            btn.scrollIntoView({ block: 'center', inline: 'center' });
            return btn;
            """
        )
    except WebDriverException:
        return None


def _click_1v1_pop_confirm(driver, btn: WebElement | None = None) -> bool:
    if _click_1v1_pop_confirm_js(driver):
        return True
    if btn is None:
        btn = _find_1v1_pop_confirm_el(driver)
    if btn in (None, "disabled"):
        return False
    try:
        _scroll_1v1_pop_footer(driver)
        auto.human_click(driver, btn)
        btn.click()
        driver.execute_script("arguments[0].click();", btn)
        return True
    except WebDriverException:
        return False


def _1v1_pop_saving(driver) -> bool:
    for kw in ("加载中", "保存中", "提交中", "处理中", "上传中"):
        if auto.page_has_text(driver, kw):
            return True
    return False


def _1v1_pop_save_error(driver) -> str:
    try:
        return driver.execute_script(
            """
            const vis = (el) => el && el.offsetParent !== null && el.getClientRects().length > 0;
            for (const el of document.querySelectorAll('.spaui-toast, .spaui-message-error')) {
              if (!vis(el)) continue;
              const s = (el.innerText || '');
              if (/失败|错误/.test(s)) return s.slice(0, 120);
            }
            return '';
            """
        ) or ""
    except WebDriverException:
        return ""


def _1v1_pop_save_success(driver) -> bool:
    """底部弹层关闭 = 保存成功；或出现 toast。"""
    try:
        return bool(
            driver.execute_script(
                """
                const vis = (el) => {
                  if (!el) return false;
                  const r = el.getBoundingClientRect();
                  return r.width > 8 && r.height > 8 && el.offsetParent !== null;
                };
                for (const el of document.querySelectorAll('.spaui-toast, .spaui-message')) {
                  if (!vis(el)) continue;
                  const s = (el.innerText || '');
                  if (/成功|已保存|已添加/.test(s) && !/失败|错误/.test(s)) return true;
                }
                const foot = document.querySelector('.x-elem-create-pop-foot');
                const wrap = document.querySelector('.x-elem-create-pop-wrap, .x-elem-create-pop');
                const footOpen = foot && vis(foot);
                const wrapOpen = wrap && vis(wrap);
                const popInputs = Array.from(document.querySelectorAll(
                  '.x-elem-create-pop-wrap input[placeholder*="请输入文案"], '
                  + '.x-elem-create-pop input[placeholder*="请输入文案"]'
                )).filter(vis);
                if (!footOpen && popInputs.length === 0) return true;
                if (!footOpen && !wrapOpen) return true;
                return false;
                """
            )
        )
    except WebDriverException:
        return False


def wait_1v1_pop_save_done(driver, timeout: float = 40) -> None:
    """点「确定」后等弹层关；已出现「创建成功」就不再点确定，避免多出几组图文。"""
    end = time.time() + timeout
    last_busy = 0.0
    saw_created = False
    while time.time() < end:
        err = _1v1_pop_save_error(driver)
        if err:
            auto.screenshot(driver, "1v1_pop_save_error")
            raise TimeoutException(f"1:1 新建图文保存失败：{err}")

        try:
            toast_ok = bool(
                driver.execute_script(
                    """
                    const vis = (el) => el && el.offsetParent !== null && el.getClientRects().length > 0;
                    for (const el of document.querySelectorAll('.spaui-toast, .spaui-message')) {
                      if (!vis(el)) continue;
                      const s = (el.innerText || '');
                      if (/创建成功|保存成功|已保存|已添加/.test(s) && !/失败|错误/.test(s)) return true;
                    }
                    return false;
                    """
                )
            )
        except WebDriverException:
            toast_ok = False
        if toast_ok:
            saw_created = True

        if saw_created or _1v1_pop_save_success(driver):
            if not _1v1_pop_foot_visible(driver) or saw_created:
                log("1:1 新建图文保存成功（弹层已关闭或已创建成功）")
                time.sleep(0.5)
                return

        if _1v1_pop_saving(driver):
            if time.time() - last_busy > 3:
                log("等待 1:1 保存中…")
                last_busy = time.time()
            time.sleep(0.4)
            continue

        time.sleep(0.35)

    if saw_created:
        log("已看到「创建成功」，不再重试确定")
        return
    auto.screenshot(driver, "1v1_pop_save_timeout")
    raise TimeoutException("点「确定」后弹层未关闭，保存未成功")


def confirm_new_image_text(driver) -> None:
    """点 footer「确定」，等弹层关闭后再继续。"""
    if not _1v1_create_pop_open(driver):
        if _1v1_saved_in_workspace(driver):
            log("1:1 弹窗已关且内容已在工作区，跳过点确定")
            return
        auto.screenshot(driver, "1v1_pop_not_open")
        raise TimeoutException("1:1 新建弹窗未打开，无法点底部「确定」")

    ready = _uploaded_slot_count(driver)
    if ready < 3:
        auto.screenshot(driver, "1v1_confirm_before_upload")
        raise TimeoutException(f"图片未传完（当前预览 {ready} 张），不点「确定」")

    _flush_1v1_inputs(driver)
    _scroll_1v1_pop_footer(driver)

    end = time.time() + 20
    clicked = False
    while time.time() < end:
        btn = _find_1v1_pop_confirm_el(driver)
        if btn == "disabled":
            _flush_1v1_inputs(driver)
            time.sleep(0.35)
            continue
        if not clicked:
            if _click_1v1_pop_confirm_js(driver) or (btn is not None and _click_1v1_pop_confirm(driver, btn)):
                log("已点击 .x-elem-create-pop-foot「确定」，等待弹层关闭…")
                clicked = True
                wait_1v1_pop_save_done(driver, timeout=40)
                return
        if btn is None and _1v1_pop_save_success(driver):
            log("1:1 新建图文已保存")
            return
        time.sleep(0.3)

    auto.screenshot(driver, "1v1_no_confirm")
    raise TimeoutException("找不到或无法点击 .x-elem-create-pop-foot 底部「确定」")


def _brand_is_selected(driver, brand: str) -> bool:
    """以工作区勾选卡片为准；侧栏「自定义」只是类型标签，不是品牌名。"""
    try:
        return bool(
            driver.execute_script(
                """
                const brand = arguments[0];
                const b = brand.replace(/\\s+/g, '');
                const vis = (el) => {
                  if (!el) return false;
                  const r = el.getBoundingClientRect();
                  return r.width > 8 && r.height > 8 && el.offsetParent !== null;
                };
                const hasBrand = (el) => ((el.innerText || '') + '').replace(/\\s+/g, '').includes(b);
                const isCheckedCard = (el) => {
                  if (!hasBrand(el)) return false;
                  const cls = (el.className || '') + '';
                  if (/checked|active|selected/.test(cls)) return true;
                  const mark = el.querySelector(
                    '.spaui-checkbox-indicator, .x-checkable-mark, [class*="check"]'
                  );
                  if (mark && vis(mark)) return true;
                  return false;
                };
                for (const el of document.querySelectorAll(
                  '.x-checkable-div, .x-checkable-product-item, .x-checkable, [class*="checkable"]'
                )) {
                  if (!vis(el) || !hasBrand(el)) continue;
                  if (isCheckedCard(el)) return true;
                }
                for (const el of document.querySelectorAll(
                  '.x-checkable-div.checked, .x-checkable-div.active, .x-checkable-product-item.checked'
                )) {
                  if (vis(el) && hasBrand(el)) return true;
                }
                for (const el of document.querySelectorAll('.x-anchor-item')) {
                  if (!vis(el)) continue;
                  const raw = (el.innerText || '').trim();
                  if (!raw.includes('品牌形象')) continue;
                  if (raw.replace(/\\s+/g, '').includes(b)) return true;
                }
                return false;
                """,
                brand,
            )
        )
    except WebDriverException:
        return False


def _sidebar_brand_name(driver) -> str:
    """侧栏品牌形象展示名（跳过「自定义」类型标签）。"""
    try:
        return driver.execute_script(
            """
            const brand = arguments[0];
            const skip = new Set(['品牌形象', '自定义', '请选择']);
            const vis = (el) => el && el.offsetParent !== null && el.getClientRects().length > 0;
            for (const el of document.querySelectorAll('.x-anchor-item')) {
              if (!vis(el)) continue;
              const raw = (el.innerText || '').trim();
              if (!raw.includes('品牌形象')) continue;
              const lines = raw.split(/\\n+/).map((s) => s.trim()).filter(Boolean);
              for (const line of lines) {
                if (line.includes(brand)) return brand;
              }
              for (let i = lines.length - 1; i >= 0; i--) {
                const line = lines[i];
                if (skip.has(line)) continue;
                if (line.includes('请选择')) continue;
                if (line.length > 20) continue;
                return line;
              }
            }
            for (const el of document.querySelectorAll(
              '.x-checkable-div.checked, .x-checkable-product-item.checked'
            )) {
              if (!vis(el)) continue;
              const t = (el.innerText || '').trim();
              if (t.includes(brand)) return brand;
              const first = t.split(/\\n+/).map((s) => s.trim()).find((s) => s && s.length <= 20);
              if (first) return first;
            }
            return '';
            """,
            auto.BRAND_NAME,
        ) or ""
    except WebDriverException:
        return ""


def ensure_brand(driver, brand: str) -> None:
    """核对品牌形象是否为信为扬，不对则改选。select_brand 内部已校验，不再用侧栏「自定义」误判。"""
    log(f"核对品牌形象是否为「{brand}」…")
    if _brand_is_selected(driver, brand):
        log(f"品牌形象已是「{brand}」，无需改选")
        return
    log(f"开始选择品牌形象：{brand}")
    auto.select_brand(driver, brand)
    log(f"已确认品牌形象：{brand}")


def submit_creative_update(driver) -> None:
    """最后一步：只点左侧 .x-left-card-foot 里 data-hottag=Click.AdCreativePage.Submit 的「提交关键词-创意」。"""
    end = time.time() + 16
    while time.time() < end:
        try:
            hit = driver.execute_script(
                """
                const vis = (el) => {
                  if (!el) return false;
                  const r = el.getBoundingClientRect();
                  return r.width > 8 && r.height > 8 && el.offsetParent !== null;
                };
                const inOverlay = (el) => !!el.closest(
                  '.x-elem-create-pop-wrap, .x-elem-create-pop, .spaui-dialog, .spaui-modal, .spaui-drawer'
                );
                const clickBtn = (btn) => {
                  if (!btn || !vis(btn) || inOverlay(btn)) return false;
                  const cls = btn.className || '';
                  if (btn.disabled || cls.includes('disabled') || cls.includes('is-disabled')) return false;
                  const t = ((btn.innerText || '') + '').replace(/\\s+/g, '');
                  if (!t.includes('提交关键词') && !t.includes('提交创意')) return false;
                  btn.scrollIntoView({ block: 'center', inline: 'center' });
                  btn.focus();
                  const r = btn.getBoundingClientRect();
                  const opts = {
                    bubbles: true, cancelable: true, view: window,
                    clientX: r.left + r.width / 2, clientY: r.top + r.height / 2,
                  };
                  ['pointerdown', 'mousedown', 'mouseup', 'click'].forEach((type) => {
                    btn.dispatchEvent(new MouseEvent(type, opts));
                  });
                  if (typeof btn.click === 'function') btn.click();
                  return true;
                };
                const foot = document.querySelector('.x-left-card-foot');
                if (foot && vis(foot)) {
                  const btn = foot.querySelector(
                    'button[data-hottag="Click.AdCreativePage.Submit"]'
                  );
                  if (clickBtn(btn)) return true;
                }
                for (const btn of document.querySelectorAll(
                  'button[data-hottag="Click.AdCreativePage.Submit"]'
                )) {
                  if (clickBtn(btn)) return true;
                }
                return false;
                """
            )
        except WebDriverException:
            hit = False
        if hit:
            log("已点击：提交关键词-创意（Click.AdCreativePage.Submit）")
            time.sleep(1.2)
            return
        time.sleep(0.3)
    auto.screenshot(driver, "1v1_no_submit")
    raise TimeoutException(
        "找不到左侧「提交关键词-创意」按钮（data-hottag=Click.AdCreativePage.Submit）"
    )


def _click_update_confirm_dialog(driver) -> bool:
    """只点「确认修改/确认提交」二次弹窗里的确定。"""
    try:
        return bool(
            driver.execute_script(
                """
                const vis = (el) => el && el.offsetParent !== null && el.getClientRects().length > 0;
                for (const dlg of document.querySelectorAll('.spaui-dialog, .spaui-modal')) {
                  if (!vis(dlg)) continue;
                  const t = (dlg.innerText || '');
                  if (!(t.includes('确认修改') || t.includes('确认提交'))) continue;
                  const btn = Array.from(dlg.querySelectorAll('button.spaui-button-primary'))
                    .find((b) => {
                      const x = ((b.innerText || '').trim());
                      return x === '确定' || x === '确认';
                    });
                  if (btn && !btn.disabled) {
                    btn.click();
                    return true;
                  }
                }
                return false;
                """
            )
        )
    except WebDriverException:
        return False


def _slot_has_image(driver, slot_idx: int) -> bool:
    """第 N 个上传块是否已出现预览图（send_keys 成功不等于已传到后台）。"""
    try:
        return bool(
            driver.execute_script(
                """
                const idx = arguments[0];
                const pop = document.querySelector('.x-elem-create-pop');
                if (!pop) return false;
                const blocks = Array.from(pop.querySelectorAll('.x-up-block, .x-up-dotbg'));
                const block = blocks[idx];
                if (!block) return false;
                const img = block.querySelector('img[src], .odc-figure-img, .odc-figure.has-src img');
                if (img && (img.getAttribute('src') || '').length > 8) return true;
                if (block.querySelector('.odc-figure.has-src, .has-src')) return true;
                const st = window.getComputedStyle(block);
                if (st.backgroundImage && st.backgroundImage !== 'none') return true;
                return false;
                """,
                slot_idx,
            )
        )
    except WebDriverException:
        return False


def _uploaded_slot_count(driver) -> int:
    return sum(1 for i in range(4) if _slot_has_image(driver, i))


def _wait_slot_image(driver, slot_idx: int, timeout: float = 22) -> bool:
    end = time.time() + timeout
    while time.time() < end:
        if _slot_has_image(driver, slot_idx):
            return True
        if auto.page_has_text(driver, "上传中") or auto.page_has_text(driver, "正在上传"):
            time.sleep(0.4)
            continue
        time.sleep(0.35)
    return _slot_has_image(driver, slot_idx)


def _wait_1v1_create_pop(driver, timeout: float = 12) -> WebElement:
    """等「新建图文」弹窗出现，后续上传/填文案只在弹窗内操作。"""
    end = time.time() + timeout
    while time.time() < end:
        for css in (".x-elem-create-pop", ".x-elem-create-pop-wrap"):
            for el in driver.find_elements(By.CSS_SELECTOR, css):
                if _visible(el):
                    return el
        time.sleep(0.3)
    auto.screenshot(driver, "1v1_pop_missing")
    raise TimeoutException("点击「+」后未出现「新建图文」弹窗")


def _wait_slots_uploaded(driver, need: int, timeout: float = 28) -> int:
    end = time.time() + timeout
    last = -1
    while time.time() < end:
        n = _uploaded_slot_count(driver)
        if n != last:
            log(f"预览图 {n}/{need}")
            last = n
        if n >= need:
            return n
        _click_media_confirm(driver)
        time.sleep(0.4)
    return _uploaded_slot_count(driver)


def fill_1v1_slots(driver, pairs: list[tuple[Path, str]]) -> None:
    """整页找 input[type=file] 后 send_keys（file 不在弹窗 DOM 里，不能只在弹窗内找）。"""
    pop = _wait_1v1_create_pop(driver)
    _TEXT_BOX_CSS = (
        'input[placeholder*="请输入文案"], '
        'div.meta-input.spaui-div-input[contenteditable="true"], '
        'div.emoji-input[contenteditable="true"]'
    )
    end = time.time() + 12
    inputs: list[WebElement] = []
    while time.time() < end:
        inputs = [el for el in pop.find_elements(By.CSS_SELECTOR, _TEXT_BOX_CSS) if _visible(el)]
        if len(inputs) >= 3:
            break
        time.sleep(0.3)
    if len(inputs) < 3:
        auto.screenshot(driver, "1v1_no_text_inputs")
        raise TimeoutException("新建图文弹窗内输入框未出现")

    n = min(4, len(pairs), len(inputs))
    files = driver.find_elements(By.CSS_SELECTOR, 'input[type="file"]')
    if len(files) < n:
        auto.screenshot(driver, "1v1_no_file_inputs")
        raise TimeoutException(f"图片上传框不足：找到 {len(files)} 个，需要 {n} 个")

    for i in range(n):
        path = str(pairs[i][0].resolve())
        try:
            files[i].send_keys(path)
            log(f"已选择第 {i + 1} 张：{pairs[i][0].name}")
        except WebDriverException as exc:
            auto.screenshot(driver, f"1v1_no_file_{i + 1}")
            raise TimeoutException(f"第 {i + 1} 张图 send_keys 失败：{exc}") from exc
        time.sleep(0.12)

    log("4 槽已提交，等待后台并发上传…")
    _wait_upload_idle(driver)
    _click_media_confirm(driver)
    ready = _wait_slots_uploaded(driver, need=min(3, n), timeout=28)
    if ready < min(3, n):
        files = driver.find_elements(By.CSS_SELECTOR, 'input[type="file"]')
        for i in range(n):
            if _slot_has_image(driver, i):
                continue
            target = files[i] if i < len(files) else (files[-1] if files else None)
            if target is None:
                continue
            try:
                target.send_keys(str(pairs[i][0].resolve()))
                log(f"第 {i + 1} 张未见预览，补传")
            except WebDriverException:
                pass
        _wait_upload_idle(driver)
        _click_media_confirm(driver)
        ready = _wait_slots_uploaded(driver, need=min(3, n), timeout=16)
    if ready < min(3, n):
        auto.screenshot(driver, "1v1_not_enough_images")
        raise TimeoutException(f"点确定前只有 {ready} 张图预览，至少需要 3 张")
    log(f"1:1 弹窗内已有预览图 {ready} 张")

    boxes = [el for el in pop.find_elements(By.CSS_SELECTOR, _TEXT_BOX_CSS) if _visible(el)]
    for i in range(n):
        if i >= len(boxes):
            break
        text = pairs[i][1]
        try:
            auto.human_click(driver, boxes[i])
            auto.fill_meta_text(driver, boxes[i], text)
            got = driver.execute_script(
                """
                const el = arguments[0];
                const want = (arguments[1] + '').replace(/\\s+/g, '');
                const cur = ((el.innerText || el.textContent || el.value || '') + '')
                  .replace(/\\s+/g, '');
                return !want || cur.includes(want.slice(0, Math.min(4, want.length)));
                """,
                boxes[i],
                text,
            )
            if not got:
                auto.fill_contenteditable(driver, boxes[i], text)
            log(f"已填第 {i + 1} 条文案：{text}")
        except WebDriverException as exc:
            auto.screenshot(driver, f"1v1_text_{i+1}_fail")
            raise TimeoutException(f"第 {i + 1} 条文案填写失败：{exc}") from exc
        time.sleep(0.15)


def _submit_result_fail_reason(driver) -> str:
    try:
        return driver.execute_script(
            """
            const vis = (el) => el && el.offsetParent !== null && el.getClientRects().length > 0;
            const t = ((document.body && document.body.innerText) || '');
            if (/组太多|至多可包含\\s*1\\s*组|image_text_list/.test(t)) {
              const m = t.match(/图文[^\\n]{0,80}|组太多[^\\n]{0,40}/);
              return (m && m[0]) || '1:1图文组数超过上限（最多 1 组）';
            }
            if (/0\\s*个成功/.test(t) && /失败/.test(t)) {
              return '创意提交失败（0个成功）';
            }
            for (const el of document.querySelectorAll('.spaui-dialog, .spaui-modal')) {
              if (!vis(el)) continue;
              const s = el.innerText || '';
              if (s.includes('创意提交结果') && /失败/.test(s) && !/个创意提交成功/.test(s)) {
                return s.slice(0, 160);
              }
            }
            return '';
            """
        ) or ""
    except WebDriverException:
        return ""


def wait_update_success(driver, timeout: float = 40) -> None:
    end = time.time() + timeout
    while time.time() < end:
        if auto.page_has_text(driver, "确认提交") or auto.page_has_text(driver, "确认修改"):
            if _click_update_confirm_dialog(driver):
                log("已点击二次确认弹窗「确定」")
            time.sleep(0.5)
        fail = _submit_result_fail_reason(driver)
        if fail:
            auto.screenshot(driver, "1v1_submit_rejected")
            if auto.click_visible_text(driver, "返回继续编辑", timeout=2):
                time.sleep(0.5)
            raise TimeoutException(f"创意提交被拒：{fail}")
        try:
            ok = bool(
                driver.execute_script(
                    """
                    const t = ((document.body && document.body.innerText) || '');
                    if (/0\\s*个成功/.test(t) || /组太多/.test(t)) return false;
                    return (
                      t.includes('创意提交成功')
                      || t.includes('个创意提交成功')
                      || t.includes('修改成功')
                      || t.includes('更新成功')
                    );
                    """
                )
            )
        except WebDriverException:
            ok = auto.page_has_text(driver, "创意提交成功")
        if ok:
            log("1:1 图文提交成功")
            if auto.click_visible_text(driver, "返回创意管理", timeout=2):
                time.sleep(0.6)
            return
        time.sleep(0.4)
    auto.screenshot(driver, "1v1_no_success")
    raise TimeoutException("未看到创意更新成功")


def fill_one(driver, job: dict, skip_submit: bool, force: bool) -> None:
    product = job["产品名"]
    plan = job["计划"]
    open_creative_list(driver)
    search_creative(driver, plan)
    open_edit_page(driver, plan)
    ensure_brand(driver, auto.BRAND_NAME)
    click_all_components(driver)

    has_1v1 = already_has_1v1(driver)
    if has_1v1 and not force:
        log(f"跳过 1:1 上传（已有 1 组图文，平台最多 1 组）：{product} / {plan}")
        ensure_single_1v1_group(driver)
    else:
        enable_1v1_card(driver)
        open_1v1_workspace(driver)
        time.sleep(0.4)
        if already_has_1v1(driver) and not force:
            log(f"跳过 1:1 上传（工作区已有 1 组）：{product} / {plan}")
            ensure_single_1v1_group(driver)
        else:
            pairs = resolve_four_images(product)
            click_add_component(driver)
            fill_1v1_slots(driver, pairs)
            confirm_new_image_text(driver)
            ensure_single_1v1_group(driver)
            auto.screenshot(driver, f"1v1_filled_{product}")

    if skip_submit:
        log("已跳过提交（--skip-submit）")
        return
    submit_creative_update(driver)
    wait_update_success(driver)
    mark_done(plan)
    mark_1v1_excel_done(product)
    log(f"完成 1:1 图文：{product} / {plan}")


def run_jobs(driver, jobs: list[dict], skip_submit: bool, force: bool, login_timeout: int) -> int:
    failed = 0
    for job in jobs:
        try:
            if not auto.driver_alive(driver):
                driver = auto.ensure_driver_alive(driver, login_timeout)
                driver = ensure_session(driver, login_timeout)
            else:
                auto.remember_main_window(driver)
        except Exception as exc:
            log(f"浏览器恢复失败：{exc}")
            failed += 1
            continue
        try:
            fill_one(driver, job, skip_submit=skip_submit, force=force)
            try:
                open_creative_list(driver)
            except WebDriverException:
                pass
            time.sleep(0.6)
        except Exception as exc:
            failed += 1
            log(f"{job.get('产品名')} 失败：{exc}")
            try:
                auto.screenshot(driver, f"error_1v1_{job.get('产品名')}")
            except WebDriverException:
                pass
            try:
                if auto.driver_alive(driver):
                    open_creative_list(driver)
                else:
                    driver = auto.ensure_driver_alive(driver, login_timeout)
                    driver = ensure_session(driver, login_timeout)
            except WebDriverException:
                pass
    return failed


def parse_args() -> argparse.Namespace:
    p = argparse.ArgumentParser(description="给已上线创意补 1:1 图文")
    p.add_argument(
        "--product",
        action="append",
        default=[],
        help="指定产品，可重复；默认只处理 1v1图文=未上",
    )
    p.add_argument("--account", default="", help="账户名或账户id")
    p.add_argument("--dry-run", action="store_true", help="只核对产品和文案，不打开浏览器")
    p.add_argument("--preview-images", action="store_true", help="只生成 4 张合成图，不打开后台")
    p.add_argument("--skip-submit", action="store_true", help="填完不点提交")
    p.add_argument("--force", action="store_true", help="已有 1:1 也重做")
    p.add_argument("--login-timeout", type=int, default=300)
    p.add_argument("--limit", type=int, default=0)
    return p.parse_args()


def main() -> int:
    args = parse_args()
    sys.stdout.reconfigure(encoding="utf-8")

    try:
        n_flush = flush_pending_product_status(PRODUCT_XLSX)
        if n_flush:
            log(f"已补写产品名表待处理状态 {n_flush} 条（此前 Excel 占用未能写入）")
    except Exception as exc:
        log(f"警告：补写产品名表状态失败：{exc}")

    try:
        auto.resolve_account(args.account)
    except RuntimeError as exc:
        log(str(exc))
        return 1

    col = ensure_product_column(PRODUCT_XLSX, "1v1图文")
    if col:
        log(f"产品名表列：{col}")
    else:
        log("警告：未能确认「1v1图文」列")
    try:
        count_col = ensure_upload_count_column(PRODUCT_XLSX)
        if count_col:
            log(f"产品名表列：{count_col}")
    except PermissionError:
        log("警告：未能写入上线次数")

    names = list(args.product or [])
    if not names:
        names = load_product_list(
            PRODUCT_XLSX, status_filter="未上", status_column="1v1图文"
        )
    if args.limit and args.limit > 0:
        names = names[: args.limit]
    jobs = build_jobs(names)
    if not jobs:
        if args.product:
            log("没有可处理的产品（需在 config.xlsx 有计划名）")
        else:
            log(
                "没有可处理的产品。请把「1v1图文」设为「未上」"
                "（提交成功后会改为「已上」），并确认 config 有计划名。"
            )
        return 1

    for job in jobs:
        crawled = load_crawled_1v1(job["产品名"])
        packs = build_copy_pack(job["产品名"])
        print("-" * 50)
        print(f"产品　　：{job['产品名']}")
        print(f"计划/创意：{job['计划']}")
        print(f"1v1来源：前台 {len(crawled)} 组" if crawled else "1v1来源：合成兜底")
        if crawled:
            for i, (path, field) in enumerate(crawled, 1):
                print(f"  前台{i}. 框={field}  图={path.name}")
        for i, p in enumerate(packs, 1):
            print(f"  合成{i}. 框={p['field']}  图={' / '.join(p['lines'])}  [{p['category']}]")

    if args.preview_images:
        for job in jobs:
            resolve_four_images(job["产品名"])
        log(f"已生成预览图，目录：{OUT_DIR}")
        return 0

    if args.dry_run:
        log(f"dry-run 完成，共 {len(jobs)} 个")
        return 0

    LOG_DIR.mkdir(parents=True, exist_ok=True)
    driver = auto.create_driver()
    try:
        driver = ensure_session(driver, args.login_timeout)
        failed = run_jobs(
            driver,
            jobs,
            skip_submit=args.skip_submit,
            force=args.force,
            login_timeout=args.login_timeout,
        )
        if failed:
            log(f"本批完成，失败 {failed} 个")
            return 1
        log(f"本批全部完成：{len(jobs)} 个")
        return 0
    finally:
        driver.quit()


if __name__ == "__main__":
    raise SystemExit(main())
