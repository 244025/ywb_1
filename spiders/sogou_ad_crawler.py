# -*- coding: utf-8 -*-
"""搜狗搜索前台广告爬虫。

上线前单独跑。按卡片上的「广告」标记拆模块：标题、描述、1v1图文、侧边图、短/长子链、公司。
短子链和长子链只入库，不上投放；以后要补上线时再单独开。
异品广告只记文案和图片 URL，不下载，不作为上线物料。
腾讯电脑管家（含公司名「电脑管家」）即使标题同名也不下载图。
我方广告（公司名含「信为扬」）只记文案，不下载前台图和 1v1 图。
没有创意组件图时留空，不用品牌图（brand_img）补前台图。
同名 1v1 图压成 800×800；侧边/普通素材压成 1280×720、≤400KB。
默认无窗口。验证码先跳过；连续过不去会弹窗等人过，过完再切回后台。
结果仍写 CSV/Excel；若存在 mysql.json（或加 --mysql）会同步写入本地 MySQL。
我方落地页只从你提供的表读取（默认 config.xlsx）。

输入（都可缺，按能读到的拼任务）：
  - 产品：产品库默认启用且上线次数为 0，或 --product
  - 搜索词：用 词配置.csv 的模板把 {产品名} 换成产品名（可用 --keywords / --keywords-file 覆盖）
  - 落地页：config.xlsx 的落地页列，或任务表里的落地页列

用法：
  python spiders/sogou_ad_crawler.py --offline-test "落地页/打字通 - 搜狗搜索.html" --product 打字通
  python spiders/sogou_ad_crawler.py --product 打字通 --pages 3
  python spiders/sogou_ad_crawler.py --mysql
  python spiders/sogou_ad_crawler.py --mysql-import "spiders/output/sogou_ads_20260903_164551.csv"
  python spiders/sogou_ad_crawler.py
  python spiders/sogou_ad_crawler.py --product 打字通 --show
  python spiders/sogou_ad_crawler.py --status 启用 --resume
"""
from __future__ import annotations

import argparse
import csv
import hashlib
import html as html_lib
import importlib.util
import io
import json
import random
import re
import subprocess
import sys
import time
from datetime import datetime
from pathlib import Path
from typing import Any
from urllib.parse import quote, unquote
from urllib.request import Request, urlopen

from PIL import Image

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from asset_paths import IMAGE_DIR, ensure_asset_dirs  # noqa: E402
from data_loader import (  # noqa: E402
    load_config,
    load_product_list,
    product_key,
    product_name_match,
)
try:
    from spiders.mysql_store import (  # noqa: E402
        import_ads_csv,
        load_completed_jobs,
        load_mysql_config,
        save_ads_to_mysql,
    )
except ImportError:  # 直接在 spiders 目录运行时
    from mysql_store import (  # noqa: E402
        import_ads_csv,
        load_completed_jobs,
        load_mysql_config,
        save_ads_to_mysql,
    )
_header_pool_path = Path(__file__).resolve().parent / "header_pool.py"
_header_pool_spec = importlib.util.spec_from_file_location(
    "_sogou_header_pool", _header_pool_path
)
if _header_pool_spec is None or _header_pool_spec.loader is None:
    raise ImportError(f"无法加载请求头池：{_header_pool_path}")
_header_pool_mod = importlib.util.module_from_spec(_header_pool_spec)
_header_pool_spec.loader.exec_module(_header_pool_mod)
HeaderPool = _header_pool_mod.HeaderPool

HEADER_POOL = HeaderPool()
# urllib / CDP 不能原样转发的头
_URLLIB_DROP_HEADERS = {"accept-encoding"}
_CDP_DROP_HEADERS = {
    "user-agent",
    "accept",
    "accept-encoding",
    "host",
    "connection",
    "content-length",
    "cookie",
}

OUTPUT_DIR = ROOT / "spiders" / "output"
CHROMEDRIVER = ROOT / "chromedriver.exe"
PROFILE_DIR = ROOT / ".sogou_crawler_profile"
DEFAULT_PRODUCTS = ROOT / "产品名.xlsx"
DEFAULT_CONFIG = ROOT / "config.xlsx"
DEFAULT_KEYWORD_CONFIG = ROOT / "词配置.csv"
DEFAULT_HTML_SAMPLE = ROOT / "落地页" / "打字通 - 搜狗搜索.html"

MAX_PAGES = 3
PAGE_TIMEOUT = 40
COMMAND_TIMEOUT = 50
FETCH_WAIT = 12
MAX_DRIVER_RESTARTS = 3
KEYWORD_DELAY = (1.2, 2.4)
PRODUCT_DELAY = (1.5, 3.0)
CAPTCHA_MARKERS = (
    "请输入验证码",
    "安全验证",
    "unusual traffic",
    "verify.sogou",
    "antispider",
)
CAPTCHA_WAIT = 240
CAPTCHA_SKIP_MAX = 1
CAPTCHA_HEADER_RETRIES = 1
IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".webp", ".gif", ".bmp"}
CSV_FIELDS = [
    "产品名",
    "搜索词",
    "页码",
    "创意标题",
    "创意描述",
    "公司",
    "短子链",
    "长子链",
    "1v1图文",
    "广告落地页",
    "我方落地页",
    "图片地址",
    "本地图片",
    "同名",
    "可用物料",
]
ONE_V_ONE_FIELDS = [
    "产品名",
    "搜索词",
    "页码",
    "1v1文案",
    "图片地址",
    "本地图片",
    "同名",
    "可用物料",
]
PROMO_W, PROMO_H = 1280, 720
PROMO_LIMIT = 400 * 1024
ONE_V_ONE_SIZE = 800
ONE_V_ONE_LIMIT = 1024 * 1024

# 汇川搜索广告组件类型（来自搜狗前台 __biz_render）
COMP_TITLE = 1
COMP_DESC = 2
COMP_IMAGE = 8
COMP_IMAGE_TEXT = 10
COMP_BRAND = 18
COMP_LANDING = 19


def clean_text(text: str | None) -> str:
    if not text:
        return ""
    return re.sub(r"\s+", " ", str(text)).strip()


def decode_ad_text(raw: str | None) -> str:
    if not raw:
        return ""
    text = str(raw)
    for _ in range(2):
        nxt = unquote(text)
        if nxt == text:
            break
        text = nxt
    text = html_lib.unescape(text)
    text = re.sub(r"</?em>", "", text, flags=re.I)
    text = re.sub(r"<[^>]+>", " ", text)
    return clean_text(text)


def extract_json_obj(text: str, start: int) -> tuple[dict | None, int]:
    if start < 0 or start >= len(text) or text[start] != "{":
        return None, start
    depth = 0
    in_str = False
    escape = False
    for i in range(start, len(text)):
        ch = text[i]
        if in_str:
            if escape:
                escape = False
            elif ch == "\\":
                escape = True
            elif ch == '"':
                in_str = False
            continue
        if ch == '"':
            in_str = True
        elif ch == "{":
            depth += 1
        elif ch == "}":
            depth -= 1
            if depth == 0:
                raw = text[start : i + 1]
                try:
                    return json.loads(raw), i + 1
                except json.JSONDecodeError:
                    return None, i + 1
    return None, start


def _walk(obj: Any):
    if isinstance(obj, dict):
        yield obj
        for v in obj.values():
            yield from _walk(v)
    elif isinstance(obj, list):
        for v in obj:
            yield from _walk(v)


def _first_http(value: Any) -> str:
    if not isinstance(value, str) or not value.strip():
        return ""
    url = unquote(value.strip())
    if url.startswith("//"):
        url = "https:" + url
    if url.startswith("http://") or url.startswith("https://"):
        return url
    return ""


def collect_image_urls(data: dict) -> list[str]:
    urls: list[str] = []
    seen: set[str] = set()

    def add(url: str) -> None:
        url = _first_http(url)
        if not url:
            return
        low = url.lower()
        if any(x in low for x in ("gdt_stats", "gdt_click", "gdt_report", "1x1", "pixel")):
            return
        key = url.split("?")[0]
        if key in seen:
            return
        seen.add(key)
        urls.append(url.split("&imageView2")[0])

    img_list = data.get("img_list")
    creative: list[str] = []
    brand_keys: set[str] = set()
    for comp in (data.get("search_ad_info") or {}).get("component_info_list") or []:
        if not isinstance(comp, dict):
            continue
        ctype = comp.get("component_type")
        if ctype == COMP_BRAND:
            brand = (comp.get("brand") or {}).get("brand_img") or {}
            brand_url = _first_http(brand.get("image_url") or "")
            if brand_url:
                brand_keys.add(brand_url.split("?")[0])
            continue
        if ctype == COMP_IMAGE:
            creative.append(_first_http((comp.get("image") or {}).get("image_url") or ""))
        if ctype == COMP_IMAGE_TEXT:
            for item in ((comp.get("image_text_list") or {}).get("image_text") or []):
                if isinstance(item, dict):
                    creative.append(_first_http((item.get("image") or {}).get("image_url") or ""))

    def add_creative(url: str) -> None:
        cleaned = _first_http(url)
        if cleaned and cleaned.split("?")[0] in brand_keys:
            return
        add(url)

    add_creative(str(data.get("img") or ""))
    if isinstance(img_list, list):
        for item in img_list:
            add_creative(str(item or ""))
    elif isinstance(img_list, str):
        add_creative(img_list)
    for url in creative:
        add_creative(url)
    return urls


def extract_from_biz(data: dict) -> dict[str, str]:
    title = ""
    desc = ""
    company = decode_ad_text(str(data.get("corporate_image_name") or ""))
    landing = ""
    for comp in (data.get("search_ad_info") or {}).get("component_info_list") or []:
        if not isinstance(comp, dict):
            continue
        ctype = comp.get("component_type")
        if ctype == COMP_TITLE:
            title = decode_ad_text((comp.get("text") or {}).get("content")) or title
        elif ctype == COMP_DESC:
            desc = decode_ad_text((comp.get("text") or {}).get("content")) or desc
        elif ctype == COMP_BRAND and not company:
            company = decode_ad_text(
                ((comp.get("brand") or {}).get("brand_name") or {}).get("content")
            )
        elif ctype == COMP_LANDING and not landing:
            contents = (comp.get("landing_page") or {}).get("content") or []
            if contents and isinstance(contents[0], dict):
                landing = str(contents[0].get("dest_url") or "").strip()

    if not landing:
        landing = str(data.get("mqq_landing_page") or "").split("&qz_gdt=")[0].split("&click_ext=")[0]
    if not landing:
        for node in _walk(data.get("search_ad_info") or {}):
            url = str(node.get("dest_url") or "").strip()
            if url.startswith("http"):
                landing = url.split("&qz_gdt=")[0]
                break
    if not title:
        title = decode_ad_text(str(data.get("txt") or ""))
    if not desc:
        desc = decode_ad_text(str(data.get("desc") or ""))
    if title and desc and title == desc:
        desc = ""

    page_no = 1
    apurl = str(data.get("apurl") or "")
    m = re.search(r"page_number=(\d+)", apurl)
    if m:
        page_no = int(m.group(1)) + 1

    images = collect_image_urls(data)
    return {
        "创意标题": title,
        "创意描述": desc,
        "公司": company,
        "广告落地页": landing,
        "图片地址": ";".join(images),
        "页码": str(page_no),
        "advertiser_id": str(data.get("advertiser_id") or ""),
        "creative_id": str(data.get("creative_id") or ""),
    }


def _extract_balanced(html: str, start: int, tag: str = "div") -> tuple[str, int]:
    open_tag = f"<{tag}"
    close_tag = f"</{tag}>"
    n = len(html)
    i = start
    if html[i : i + len(open_tag)].lower() != open_tag:
        found = html.lower().find(open_tag, i)
        if found < 0:
            return "", start
        i = found
    depth = 0
    j = i
    low = html.lower()
    while j < n:
        nxt_open = low.find(open_tag, j)
        nxt_close = low.find(close_tag, j)
        if nxt_close < 0:
            return html[i:], n
        if nxt_open >= 0 and nxt_open < nxt_close:
            endc = nxt_open + len(open_tag)
            if endc < n and low[endc] not in " \t\r\n/>":
                j = endc
                continue
            depth += 1
            j = endc
            continue
        depth -= 1
        j = nxt_close + len(close_tag)
        if depth <= 0:
            return html[i:j], j
    return html[i:], n


def _class_inner(block: str, cls: str) -> str:
    m = re.search(
        rf'class="[^"]*{re.escape(cls)}[^"]*"[^>]*>(.*?)</(?:a|span|p|h4|h5)>',
        block,
        flags=re.I | re.S,
    )
    return decode_ad_text(m.group(1) if m else "")


def _img_src(tag_or_block: str) -> str:
    m = re.search(r'<img[^>]+src="([^"]+)"', tag_or_block, flags=re.I)
    if not m:
        return ""
    return _clean_img_url(html_lib.unescape(m.group(1)))


def _clean_img_url(url: str) -> str:
    url = _first_http(html_lib.unescape(url or ""))
    if not url:
        return ""
    url = re.sub(r"[&?]imageView2[^&]*", "", url)
    if url.endswith("?") or url.endswith("&"):
        url = url[:-1]
    return url


def split_ad_cards(html: str) -> list[str]:
    cards: list[str] = []
    seen_starts: set[int] = set()
    idx = 0
    marker = "p-native-update-brand-row__ad"
    while True:
        hit = html.find(marker, idx)
        if hit < 0:
            break
        cls_pos = html.rfind('class="pc-style-rb', 0, hit)
        if cls_pos < 0:
            idx = hit + 1
            continue
        div_pos = html.rfind("<div", 0, cls_pos)
        if div_pos < 0 or div_pos in seen_starts:
            idx = hit + 1
            continue
        card, end = _extract_balanced(html, div_pos, "div")
        if "p-native-update-brand-row__ad" not in card:
            idx = hit + 1
            continue
        seen_starts.add(div_pos)
        cards.append(card)
        idx = max(end, hit + 1)
    return cards


def parse_card_modules(card: str) -> dict[str, Any]:
    title = _class_inner(card, "pc-style-title")
    desc = _class_inner(card, "pc-style-desc")
    company = _class_inner(card, "p-native-update-brand-row__name")
    shorts = [
        decode_ad_text(t)
        for t in re.findall(
            r'class="[^"]*p-ssb-txt[^"]*"[^>]*>\s*(?:<span>)?(.*?)(?:</span>)?\s*</a>',
            card,
            flags=re.I | re.S,
        )
    ]
    shorts = [s for s in shorts if s and s not in {"广告", "|"}]
    longs: list[str] = []
    for m in re.finditer(
        r'<div[^>]*class="[^"]*p-lsb-item(?!-)[^"]*"[^>]*>',
        card,
        flags=re.I,
    ):
        item, _ = _extract_balanced(card, m.start(), "div")
        tag = _class_inner(item, "p-lsb-tag")
        txt = _class_inner(item, "p-lsb-txt")
        if tag or txt:
            longs.append(f"{tag}{txt}")
    ones: list[dict[str, str]] = []
    for m in re.finditer(r'<li[^>]*class="[^"]*p-img-item[^"]*"[^>]*>', card, flags=re.I):
        item, _ = _extract_balanced(card, m.start(), "li")
        text = _class_inner(item, "p-item-text")
        src = _img_src(item)
        if text or src:
            ones.append({"文案": text, "图片地址": src, "本地图片": ""})
    side: list[str] = []
    for m in re.finditer(
        r'<div[^>]*class="[^"]*p-native-update-single-pic-wrap[^"]*"[^>]*>',
        card,
        flags=re.I,
    ):
        wrap, _ = _extract_balanced(card, m.start(), "div")
        src = _img_src(wrap)
        if src:
            side.append(src)
    if not side:
        for m in re.finditer(r'<img[^>]*class="[^"]*flake-cover[^"]*"[^>]*>', card, flags=re.I):
            src = _img_src(m.group(0))
            if src:
                side.append(src)
    brand_urls = _brand_image_urls(card)
    for item in ones:
        if _img_key(item.get("图片地址") or "") in brand_urls:
            item["图片地址"] = ""
    ones = [x for x in ones if x.get("文案") or x.get("图片地址")]
    side = [u for u in side if _img_key(u) not in brand_urls]
    one_urls = {x["图片地址"] for x in ones if x.get("图片地址")}
    side = [u for u in side if u not in one_urls]
    page_no = 0
    pm = re.search(r"page_number=(\d+)", card)
    if pm:
        page_no = int(pm.group(1)) + 1
    return {
        "创意标题": title,
        "创意描述": desc,
        "公司": company,
        "短子链": "|".join(dict.fromkeys(shorts)),
        "长子链": ";".join(dict.fromkeys(longs)),
        "_1v1": ones,
        "_side": side,
        "页码": page_no,
    }


def serialize_1v1(items: list[dict[str, str]]) -> str:
    parts = []
    for it in items:
        text = (it.get("文案") or "").replace(";", " ")
        url = it.get("图片地址") or ""
        local = it.get("本地图片") or ""
        parts.append(f"{text}|||{url}|||{local}")
    return ";;".join(parts)


def parse_1v1_field(raw: str) -> list[dict[str, str]]:
    items: list[dict[str, str]] = []
    for part in (raw or "").split(";;"):
        part = part.strip()
        if not part:
            continue
        bits = part.split("|||")
        items.append(
            {
                "文案": bits[0] if bits else "",
                "图片地址": bits[1] if len(bits) > 1 else "",
                "本地图片": bits[2] if len(bits) > 2 else "",
            }
        )
    return items


def landing_index_from_json(html: str) -> dict[str, str]:
    mapping: dict[str, str] = {}
    idx = 0
    while True:
        i = html.find("window.__biz_render(", idx)
        if i < 0:
            break
        brace = html.find("{", i)
        data, end = extract_json_obj(html, brace)
        idx = end if data else i + 20
        if not data:
            continue
        parsed = extract_from_biz(data)
        title = parsed.get("创意标题") or ""
        url = parsed.get("广告落地页") or ""
        if title and url:
            mapping[title] = url
            mapping[product_key(title)] = url
    return mapping


def lookup_json_landing(index: dict[str, str], title: str) -> str:
    if title in index:
        return index[title]
    return index.get(product_key(title), "")


def _content_strings(obj: Any, acc: list[str], limit: int = 60) -> None:
    if isinstance(obj, dict):
        content = obj.get("content")
        if isinstance(content, str):
            text = decode_ad_text(content)
            if text and text != "广告" and len(text) <= limit and text not in acc:
                acc.append(text)
        for val in obj.values():
            _content_strings(val, acc, limit)
    elif isinstance(obj, list):
        for val in obj:
            _content_strings(val, acc, limit)


def parse_biz_modules(data: dict) -> dict[str, Any]:
    base = extract_from_biz(data)
    ones: list[dict[str, str]] = []
    side: list[str] = []
    shorts: list[str] = []
    longs: list[str] = []
    brand_keys: set[str] = set()
    skip = {base.get("创意标题") or "", base.get("创意描述") or "", base.get("公司") or "", "广告"}
    for comp in (data.get("search_ad_info") or {}).get("component_info_list") or []:
        if not isinstance(comp, dict):
            continue
        ctype = comp.get("component_type")
        if ctype == COMP_BRAND:
            brand = (comp.get("brand") or {}).get("brand_img") or {}
            brand_url = _clean_img_url(brand.get("image_url") or "")
            if brand_url:
                brand_keys.add(_img_key(brand_url))
            continue
        if ctype == COMP_IMAGE:
            url = _clean_img_url((comp.get("image") or {}).get("image_url") or "")
            if url:
                side.append(url)
        elif ctype == COMP_IMAGE_TEXT:
            for item in ((comp.get("image_text_list") or {}).get("image_text") or []):
                if not isinstance(item, dict):
                    continue
                text = decode_ad_text((item.get("text") or {}).get("content"))
                url = _clean_img_url((item.get("image") or {}).get("image_url") or "")
                if text or url:
                    ones.append({"文案": text, "图片地址": url, "本地图片": ""})
        elif ctype in {COMP_TITLE, COMP_DESC, COMP_LANDING}:
            continue
        else:
            keys = " ".join(str(k) for k in comp.keys()).lower()
            acc: list[str] = []
            _content_strings(comp, acc)
            acc = [t for t in acc if t not in skip]
            if any(x in keys for x in ("long_sub", "longsub", "structured")):
                longs.extend(acc)
            elif any(x in keys for x in ("sublink", "sub_link", "short_sub")):
                shorts.extend(acc)
    if not side:
        for url in str(base.get("图片地址") or "").split(";"):
            url = url.strip()
            if url and _img_key(url) not in brand_keys:
                side.append(url)
    for item in ones:
        if _img_key(item.get("图片地址") or "") in brand_keys:
            item["图片地址"] = ""
    ones = [x for x in ones if x.get("文案") or x.get("图片地址")]
    side = [u for u in side if _img_key(u) not in brand_keys]
    one_urls = {x["图片地址"] for x in ones if x.get("图片地址")}
    base["_brand_keys"] = brand_keys
    base["_1v1"] = ones
    base["_side"] = [u for u in dict.fromkeys(side) if u not in one_urls]
    base["短子链"] = "|".join(dict.fromkeys(shorts))
    base["长子链"] = ";".join(dict.fromkeys(longs))
    return base


def json_ads_index(html: str) -> dict[str, dict[str, Any]]:
    mapping: dict[str, dict[str, Any]] = {}
    idx = 0
    while True:
        i = html.find("window.__biz_render(", idx)
        if i < 0:
            break
        brace = html.find("{", i)
        data, end = extract_json_obj(html, brace)
        idx = end if data else i + 20
        if not data:
            continue
        parsed = parse_biz_modules(data)
        title = parsed.get("创意标题") or ""
        if not title:
            continue
        mapping[title] = parsed
        mapping[product_key(title)] = parsed
    return mapping


def _json_for_title(index: dict[str, dict[str, Any]], title: str) -> dict[str, Any]:
    return index.get(title) or index.get(product_key(title)) or {}


def extract_ads_from_html(
    html: str,
    product: str,
    keyword: str,
    page_no: int | None = None,
    own_landing: str = "",
) -> list[dict[str, Any]]:
    landings = landing_index_from_json(html)
    json_ads = json_ads_index(html)
    rows: list[dict[str, Any]] = []
    seen: set[str] = set()
    cards = split_ad_cards(html)
    for card in cards:
        parsed = parse_card_modules(card)
        title = parsed["创意标题"]
        if not title:
            continue
        info = _json_for_title(json_ads, title)
        desc = parsed["创意描述"] or info.get("创意描述") or ""
        company = parsed["公司"] or info.get("公司") or ""
        brand_keys = set(info.get("_brand_keys") or [])
        ones = [
            item
            for item in (
                {**x, "图片地址": "" if _img_key(x.get("图片地址") or "") in brand_keys else x.get("图片地址") or ""}
                for x in (parsed["_1v1"] or list(info.get("_1v1") or []))
            )
            if item.get("文案") or item.get("图片地址")
        ]
        side = [
            u
            for u in (parsed["_side"] or list(info.get("_side") or []))
            if _img_key(u) not in brand_keys
        ]
        shorts = parsed["短子链"] or info.get("短子链") or ""
        longs = parsed["长子链"] or info.get("长子链") or ""
        landing = lookup_json_landing(landings, title) or info.get("广告落地页") or ""
        this_page = page_no if page_no is not None else (parsed["页码"] or 1)
        fingerprint = "|".join([str(this_page), title, desc, shorts, longs])
        if fingerprint in seen:
            continue
        seen.add(fingerprint)
        same = is_same_product(product, title, desc, company)
        usable = is_usable_material(product, title, desc, company)
        all_urls = list(dict.fromkeys(side + [x["图片地址"] for x in ones if x.get("图片地址")]))
        rows.append(
            {
                "产品名": product,
                "搜索词": keyword,
                "页码": this_page,
                "创意标题": title,
                "创意描述": desc,
                "公司": company,
                "短子链": shorts,
                "长子链": longs,
                "1v1图文": serialize_1v1(ones),
                "广告落地页": landing,
                "我方落地页": own_landing,
                "图片地址": ";".join(all_urls),
                "本地图片": "",
                "同名": "是" if same else "否",
                "可用物料": "是" if usable else "否",
                "_1v1": ones,
                "_side": side,
            }
        )
    if rows:
        return rows

    idx = 0
    while True:
        i = html.find("window.__biz_render(", idx)
        if i < 0:
            break
        brace = html.find("{", i)
        data, end = extract_json_obj(html, brace)
        idx = end if data else i + 20
        if not data:
            continue
        parsed = parse_biz_modules(data)
        title = parsed["创意标题"]
        if not title:
            continue
        fingerprint = "|".join(
            [
                str(page_no if page_no is not None else parsed["页码"]),
                title,
                parsed["创意描述"],
                parsed.get("短子链") or "",
                parsed.get("长子链") or "",
            ]
        )
        if fingerprint in seen:
            continue
        seen.add(fingerprint)
        same = is_same_product(product, title, parsed["创意描述"], parsed["公司"])
        usable = is_usable_material(product, title, parsed["创意描述"], parsed["公司"])
        ones = list(parsed.get("_1v1") or [])
        side = list(parsed.get("_side") or [])
        rows.append(
            {
                "产品名": product,
                "搜索词": keyword,
                "页码": page_no if page_no is not None else int(parsed["页码"] or 1),
                "创意标题": title,
                "创意描述": parsed["创意描述"],
                "公司": parsed["公司"],
                "短子链": parsed.get("短子链") or "",
                "长子链": parsed.get("长子链") or "",
                "1v1图文": serialize_1v1(ones),
                "广告落地页": parsed["广告落地页"],
                "我方落地页": own_landing,
                "图片地址": ";".join(
                    dict.fromkeys(side + [x["图片地址"] for x in ones if x.get("图片地址")])
                ),
                "本地图片": "",
                "同名": "是" if same else "否",
                "可用物料": "是" if usable else "否",
                "_1v1": ones,
                "_side": side,
            }
        )
    return rows


def _img_key(url: str) -> str:
    return (url or "").split("?")[0]


def _brand_image_urls(card: str) -> set[str]:
    """卡片品牌行里的图是品牌信息，不是创意图。"""
    urls: set[str] = set()
    for m in re.finditer(
        r'<div[^>]*class="[^"]*p-native-update-brand-row[^"]*"[^>]*>',
        card,
        flags=re.I,
    ):
        block, _ = _extract_balanced(card, m.start(), "div")
        for im in re.finditer(r"<img\b[^>]*>", block, flags=re.I):
            src = _img_src(im.group(0))
            if src:
                urls.add(_img_key(src))
    return urls


def is_blocked_image_source(company: str, title: str = "", desc: str = "") -> bool:
    """这些广告不能当上线图：腾讯电脑管家模板，以及我方自己的信为扬广告。"""
    company = company or ""
    if "信为扬" in company:
        return True
    if "腾讯电脑管家" in company or "电脑管家" in company:
        return True
    blob = f"{title}{desc}"
    return "腾讯电脑管家" in blob


def is_usable_material(product: str, title: str, desc: str, company: str) -> bool:
    if is_blocked_image_source(company, title, desc):
        return False
    return is_same_product(product, title, desc, company)


def is_same_product(product: str, title: str, desc: str, company: str) -> bool:
    blob = f"{title}{desc}{company}"
    if not product or not blob:
        return False
    if product_name_match(product, title) or product_name_match(product, company):
        return True
    key = product_key(product)
    return bool(key) and key in product_key(blob)


def build_search_url(keyword: str, page_index: int) -> str:
    url = f"https://www.sogou.com/web?query={quote(keyword)}&ie=utf8"
    if page_index > 0:
        url += f"&page={page_index + 1}"
    return url


def page_looks_like_captcha(html: str, url: str) -> bool:
    blob = f"{html[:8000]}\n{url}".lower()
    return any(m.lower() in blob for m in CAPTCHA_MARKERS)


class CaptchaPage(RuntimeError):
    """当前页是搜狗验证码，不是普通失败。"""


def empty_ad_row(product: str, keyword: str, page_no: int, own_landing: str) -> dict[str, Any]:
    return {
        "产品名": product,
        "搜索词": keyword,
        "页码": page_no,
        "创意标题": "",
        "创意描述": "",
        "公司": "",
        "短子链": "",
        "长子链": "",
        "1v1图文": "",
        "广告落地页": "",
        "我方落地页": own_landing,
        "图片地址": "",
        "本地图片": "",
        "同名": "",
        "可用物料": "",
        "_1v1": [],
        "_side": [],
    }


def next_image_path(product: str, kind: str = "前台图") -> Path:
    ensure_asset_dirs()
    safe = re.sub(r'[\\\\/:*?"<>|]+', "_", product).strip() or "product"
    stem = f"{safe}{kind}"
    existing: list[int] = []
    for path in IMAGE_DIR.iterdir():
        if path.suffix.lower() not in IMAGE_EXTS:
            continue
        if product_key(path.stem) == product_key(stem):
            existing.append(1)
        else:
            m = re.match(rf"^{re.escape(stem)}_(\d+)$", path.stem, flags=re.I)
            if m:
                existing.append(int(m.group(1)))
    n = (max(existing) + 1) if existing else 1
    name = f"{stem}.jpg" if n == 1 else f"{stem}_{n}.jpg"
    return IMAGE_DIR / name


def next_headers() -> dict[str, str]:
    return HEADER_POOL.next()


def urllib_headers(extra: dict[str, str] | None = None) -> dict[str, str]:
    """给 urlopen 用：轮换池里头，去掉 urllib 解不了的压缩声明。"""
    headers = next_headers()
    for key in list(headers):
        if key.lower() in _URLLIB_DROP_HEADERS:
            headers.pop(key, None)
    headers["Referer"] = "https://www.sogou.com/"
    if extra:
        headers.update(extra)
    return headers


def _sec_ch_brands(raw: str) -> list[dict[str, str]]:
    brands: list[dict[str, str]] = []
    for part in (raw or "").split(","):
        m = re.search(r'"([^"]+)"\s*;\s*v="([^"]+)"', part.strip())
        if m:
            brands.append({"brand": m.group(1), "version": m.group(2)})
    return brands


def apply_browser_headers(driver, headers: dict[str, str] | None = None) -> dict[str, str]:
    """每次搜索前轮换 UA / Client Hints，避免固定指纹触发休眠。"""
    headers = dict(headers or next_headers())
    ua = headers.get("User-Agent") or HEADER_POOL.peek_ua()
    lang = headers.get("Accept-Language") or "zh-CN,zh;q=0.9"
    extra = {
        k: v
        for k, v in headers.items()
        if k.lower() not in _CDP_DROP_HEADERS
    }
    ua_payload: dict[str, Any] = {
        "userAgent": ua,
        "acceptLanguage": lang,
        "platform": "Windows",
    }
    brands = _sec_ch_brands(headers.get("sec-ch-ua") or "")
    if brands:
        ua_payload["userAgentMetadata"] = {
            "brands": brands,
            "fullVersionList": brands,
            "platform": "Windows",
            "platformVersion": "15.0.0" if "Windows NT 11" in ua else "10.0.0",
            "architecture": "x86",
            "model": "",
            "mobile": headers.get("sec-ch-ua-mobile", "?0") == "?1",
            "bitness": "64",
            "wow64": "WOW64" in ua,
        }
    try:
        driver.execute_cdp_cmd("Network.enable", {})
        try:
            driver.execute_cdp_cmd("Network.setUserAgentOverride", ua_payload)
        except Exception:
            driver.execute_cdp_cmd(
                "Network.setUserAgentOverride",
                {"userAgent": ua, "acceptLanguage": lang, "platform": "Windows"},
            )
        if extra:
            driver.execute_cdp_cmd("Network.setExtraHTTPHeaders", {"headers": extra})
    except Exception:
        pass
    return headers


def download_image_bytes(url: str, timeout: int = 20) -> bytes | None:
    cleaned = _clean_img_url(url) or _first_http(url)
    candidates = [cleaned]
    raw = _first_http(html_lib.unescape(url or ""))
    if raw and raw not in candidates:
        candidates.append(raw)
    headers = urllib_headers()
    for target in candidates:
        if not target:
            continue
        req = Request(target, headers=headers)
        try:
            with urlopen(req, timeout=timeout) as resp:
                data = resp.read()
        except Exception:
            continue
        if len(data) >= 4 * 1024:
            return data
    return None


def download_image(url: str, dest: Path, timeout: int = 20) -> Path | None:
    data = download_image_bytes(url, timeout=timeout)
    if not data:
        return None
    path = dest.with_suffix(".jpg")
    path.write_bytes(data)
    return path


def _open_rgb(data: bytes) -> Image.Image | None:
    try:
        img = Image.open(io.BytesIO(data))
        img.load()
    except Exception:
        return None
    if img.mode in {"RGBA", "P"}:
        if img.mode == "P":
            img = img.convert("RGBA")
        bg = Image.new("RGB", img.size, (255, 255, 255))
        alpha = img.split()[-1] if img.mode == "RGBA" else None
        bg.paste(img, mask=alpha)
        return bg
    if img.mode != "RGB":
        return img.convert("RGB")
    return img


def crop_cover(img: Image.Image, width: int, height: int) -> Image.Image:
    ow, oh = img.size
    if ow <= 0 or oh <= 0:
        return img.resize((width, height), Image.Resampling.LANCZOS)
    scale = max(width / ow, height / oh)
    nw = max(width, int(round(ow * scale)))
    nh = max(height, int(round(oh * scale)))
    img = img.resize((nw, nh), Image.Resampling.LANCZOS)
    left = max(0, (nw - width) // 2)
    top = max(0, (nh - height) // 2)
    return img.crop((left, top, left + width, top + height))


def save_limited_jpeg(img: Image.Image, dest: Path, limit: int) -> Path:
    dest = dest.with_suffix(".jpg")
    quality = 90
    while quality >= 40:
        img.save(dest, "JPEG", quality=quality, optimize=True)
        if dest.stat().st_size <= limit:
            return dest
        quality -= 8
    img.save(dest, "JPEG", quality=40, optimize=True)
    return dest


def fit_and_save(
    data: bytes,
    product: str,
    kind: str,
    width: int,
    height: int,
    limit: int,
) -> Path | None:
    img = _open_rgb(data)
    if img is None:
        return None
    fitted = crop_cover(img, width, height)
    dest = next_image_path(product, kind)
    return save_limited_jpeg(fitted, dest, limit)


def save_product_images(rows: list[dict[str, Any]], product: str) -> None:
    digest_cache: dict[tuple[str, str], Path] = {}
    url_cache: dict[tuple[str, str], Path] = {}

    def fetch_fit(url: str, kind: str, width: int, height: int, limit: int) -> Path | None:
        url = _clean_img_url(url)
        if not url:
            return None
        key = (kind, url)
        if key in url_cache:
            return url_cache[key]
        data = download_image_bytes(url)
        if not data:
            return None
        digest = hashlib.md5(data).hexdigest()
        dkey = (kind, digest)
        if dkey in digest_cache:
            url_cache[key] = digest_cache[dkey]
            return digest_cache[dkey]
        path = fit_and_save(data, product, kind, width, height, limit)
        if path is None:
            return None
        digest_cache[dkey] = path
        url_cache[key] = path
        return path

    for row in rows:
        ones = row.get("_1v1") or parse_1v1_field(row.get("1v1图文") or "")
        usable = row.get("同名") == "是" and row.get("可用物料") != "否"
        if usable and is_blocked_image_source(
            str(row.get("公司") or ""),
            str(row.get("创意标题") or ""),
            str(row.get("创意描述") or ""),
        ):
            usable = False
            row["可用物料"] = "否"
        if not usable:
            row["本地图片"] = ""
            for item in ones:
                item["本地图片"] = ""
            row["1v1图文"] = serialize_1v1(ones)
            row["_1v1"] = ones
            continue
        saved_side: list[str] = []
        for url in row.get("_side") or []:
            path = fetch_fit(url, "前台图", PROMO_W, PROMO_H, PROMO_LIMIT)
            if path is not None:
                saved_side.append(str(path))
        for item in ones:
            path = fetch_fit(
                item.get("图片地址") or "",
                "1v1图",
                ONE_V_ONE_SIZE,
                ONE_V_ONE_SIZE,
                ONE_V_ONE_LIMIT,
            )
            if path is not None:
                item["本地图片"] = str(path)
        row["_1v1"] = ones
        row["1v1图文"] = serialize_1v1(ones)
        row["本地图片"] = ";".join(
            saved_side + [it["本地图片"] for it in ones if it.get("本地图片")]
        )


def load_landing_map(config_path: Path) -> dict[str, str]:
    mapping: dict[str, str] = {}
    if not config_path.exists():
        return mapping
    for item in load_config(config_path):
        name = (item.get("产品名") or "").strip()
        url = (item.get("落地页链接") or "").strip()
        if name and url:
            mapping[name] = url
            mapping[product_key(name)] = url
    return mapping


def lookup_landing(mapping: dict[str, str], product: str) -> str:
    if product in mapping:
        return mapping[product]
    return mapping.get(product_key(product), "")


def load_keyword_templates(path: Path) -> list[str]:
    if not path.exists():
        raise FileNotFoundError(f"词配置不存在: {path}")
    templates: list[str] = []
    with path.open(encoding="utf-8-sig", newline="") as f:
        reader = csv.reader(f)
        rows = list(reader)
    if not rows:
        raise ValueError(f"词配置为空: {path}")
    header = [(c or "").strip() for c in rows[0]]
    col = 0
    for i, name in enumerate(header):
        if name in {"模板", "搜索词模板", "关键词模板", "template"}:
            col = i
            break
    start = 1 if header and header[col] in {"模板", "搜索词模板", "关键词模板", "template"} else 0
    for row in rows[start:]:
        if col >= len(row):
            continue
        tpl = (row[col] or "").strip()
        if tpl and not tpl.startswith("#"):
            templates.append(tpl)
    if not templates:
        raise ValueError(f"词配置里没有模板: {path}")
    return templates


def keywords_from_template(product: str, templates: list[str]) -> list[str]:
    words: list[str] = []
    seen: set[str] = set()
    for tpl in templates:
        raw = (
            tpl.replace("{产品名}", product)
            .replace("{推广组}", product)
            .replace("<>", product)
        )
        raw = clean_text(raw)
        if raw and raw not in seen:
            seen.add(raw)
            words.append(raw)
    return words


def load_jobs(
    products: list[str],
    extra_keywords: list[str],
    keywords_file: Path | None,
    template_path: Path,
    landing_map: dict[str, str],
) -> list[dict[str, str]]:
    file_jobs = load_keyword_file(keywords_file) if keywords_file else []
    if file_jobs:
        for job in file_jobs:
            if not job.get("我方落地页"):
                job["我方落地页"] = lookup_landing(landing_map, job["产品名"])
        if products:
            allow = {product_key(p) for p in products}
            file_jobs = [j for j in file_jobs if product_key(j["产品名"]) in allow]
        return file_jobs

    templates = load_keyword_templates(template_path)
    jobs: list[dict[str, str]] = []
    for product in products:
        words = extra_keywords if extra_keywords else keywords_from_template(product, templates)
        landing = lookup_landing(landing_map, product)
        for keyword in words:
            jobs.append({"产品名": product, "搜索词": keyword, "我方落地页": landing})
    return jobs


def load_keyword_file(path: Path) -> list[dict[str, str]]:
    if not path.exists():
        raise FileNotFoundError(f"搜索词文件不存在: {path}")
    jobs: list[dict[str, str]] = []
    if path.suffix.lower() in {".xlsx", ".xlsm"}:
        from openpyxl import load_workbook

        wb = load_workbook(path, data_only=True)
        ws = wb.active
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            return []
        header = [str(c or "").strip() for c in rows[0]]
        header_l = [h.lower() for h in header]

        def col(*names: str) -> int | None:
            for name in names:
                if name.lower() in header_l:
                    return header_l.index(name.lower())
            return None

        p_idx = col("产品名", "产品", "product")
        k_idx = col("搜索词", "关键词", "关键字", "keyword")
        l_idx = col("落地页", "落地页链接", "url", "链接")
        for raw in rows[1:]:
            product = str(raw[p_idx] or "").strip() if p_idx is not None else ""
            keyword = str(raw[k_idx] or "").strip() if k_idx is not None else ""
            landing = str(raw[l_idx] or "").strip() if l_idx is not None else ""
            if not keyword and product:
                keyword = product
            if keyword:
                jobs.append({"产品名": product or keyword, "搜索词": keyword, "我方落地页": landing})
        return jobs

    text = path.read_text(encoding="utf-8-sig")
    if path.suffix.lower() == ".csv":
        reader = csv.DictReader(text.splitlines())
        for row in reader:
            product = (row.get("产品名") or row.get("产品") or "").strip()
            keyword = (row.get("搜索词") or row.get("关键词") or "").strip()
            landing = (row.get("落地页") or row.get("落地页链接") or "").strip()
            if not keyword and product:
                keyword = product
            if keyword:
                jobs.append({"产品名": product or keyword, "搜索词": keyword, "我方落地页": landing})
        if jobs:
            return jobs
    for line in text.splitlines():
        line = line.strip()
        if not line or line.startswith("#"):
            continue
        jobs.append({"产品名": line, "搜索词": line, "我方落地页": ""})
    return jobs


def ads_csv_paths() -> list[Path]:
    if not OUTPUT_DIR.exists():
        return []
    paths = []
    for path in OUTPUT_DIR.glob("sogou_ads_*.csv"):
        name = path.name.lower()
        if "_1v1" in name or "offline" in name:
            continue
        paths.append(path)
    return paths


def completed_jobs_from_csv(pages: int) -> set[tuple[str, str]]:
    """CSV 里已经抓满指定页数的 (产品名, 搜索词)。

    有标题的页和全空「无广告」都算完成；一半有广告一半空页不算（多半是中途浏览器死了）。
    最新一份 CSV 末尾连续全空的搜索词也不算完成，避免把卡死写进去的空页当成已抓。
    """
    need = max(1, int(pages or 1))
    by_key: dict[tuple[str, str], dict[int, bool]] = {}
    newest = max(ads_csv_paths(), key=lambda p: p.stat().st_mtime, default=None)
    newest_groups: list[tuple[tuple[str, str], bool]] = []
    newest_last: tuple[str, str] | None = None
    newest_titled = False

    for path in ads_csv_paths():
        try:
            with path.open(encoding="utf-8-sig", newline="") as f:
                for row in csv.DictReader(f):
                    product = (row.get("产品名") or "").strip()
                    keyword = (row.get("搜索词") or "").strip()
                    if not product or not keyword:
                        continue
                    try:
                        page_no = int(row.get("页码") or 0)
                    except (TypeError, ValueError):
                        continue
                    if page_no < 1:
                        continue
                    key = (product, keyword)
                    titled = bool((row.get("创意标题") or "").strip())
                    pages_map = by_key.setdefault(key, {})
                    pages_map[page_no] = pages_map.get(page_no, False) or titled
                    if newest is not None and path == newest:
                        if newest_last is None:
                            newest_last = key
                        if key != newest_last:
                            newest_groups.append((newest_last, newest_titled))
                            newest_last = key
                            newest_titled = False
                        newest_titled = newest_titled or titled
        except OSError:
            continue
    if newest_last is not None:
        newest_groups.append((newest_last, newest_titled))

    done: set[tuple[str, str]] = set()
    for key, page_map in by_key.items():
        if len(page_map) < need:
            continue
        titled_n = sum(1 for has_title in page_map.values() if has_title)
        if titled_n == 0 or titled_n == len(page_map):
            done.add(key)

    for key, titled in reversed(newest_groups):
        if titled:
            break
        done.discard(key)
    return done


def skip_finished_jobs(
    jobs: list[dict[str, str]],
    pages: int,
    mysql_cfg: dict[str, Any] | None,
) -> list[dict[str, str]]:
    done = completed_jobs_from_csv(pages)
    if mysql_cfg:
        try:
            done |= load_completed_jobs(mysql_cfg, pages)
        except Exception as exc:
            print(f"续跑读 MySQL 失败，只用 CSV：{exc}")
    if not done:
        print("续跑：没有已完成任务，从头开始")
        return jobs
    remain = [
        job
        for job in jobs
        if (job.get("产品名") or "", job.get("搜索词") or "") not in done
    ]
    print(f"续跑：跳过已完成 {len(jobs) - len(remain)} 条，剩余 {len(remain)} 条")
    return remain


def save_results(
    rows: list[dict[str, Any]],
    stamp: str,
    mysql_cfg: dict[str, Any] | None = None,
    mysql_quiet: bool = False,
    mysql_rows: list[dict[str, Any]] | None = None,
) -> tuple[Path, Path, Path]:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    csv_path = OUTPUT_DIR / f"sogou_ads_{stamp}.csv"
    xlsx_path = OUTPUT_DIR / f"sogou_ads_{stamp}.xlsx"
    one_path = OUTPUT_DIR / f"sogou_ads_{stamp}_1v1.csv"
    with csv_path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=CSV_FIELDS, extrasaction="ignore")
        writer.writeheader()
        for row in rows:
            writer.writerow({k: row.get(k, "") for k in CSV_FIELDS})
    with one_path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=ONE_V_ONE_FIELDS, extrasaction="ignore")
        writer.writeheader()
        for row in rows:
            items = row.get("_1v1") or parse_1v1_field(row.get("1v1图文") or "")
            for item in items:
                writer.writerow(
                    {
                        "产品名": row.get("产品名", ""),
                        "搜索词": row.get("搜索词", ""),
                        "页码": row.get("页码", ""),
                        "1v1文案": item.get("文案", ""),
                        "图片地址": item.get("图片地址", ""),
                        "本地图片": item.get("本地图片", ""),
                        "同名": row.get("同名", ""),
                        "可用物料": row.get("可用物料", ""),
                    }
                )
    try:
        from openpyxl import Workbook

        wb = Workbook()
        ws = wb.active
        ws.title = "搜狗前台广告"
        ws.append(CSV_FIELDS)
        for row in rows:
            ws.append([row.get(k, "") for k in CSV_FIELDS])
        ws2 = wb.create_sheet("1v1图文")
        ws2.append(ONE_V_ONE_FIELDS)
        for row in rows:
            items = row.get("_1v1") or parse_1v1_field(row.get("1v1图文") or "")
            for item in items:
                ws2.append(
                    [
                        row.get("产品名", ""),
                        row.get("搜索词", ""),
                        row.get("页码", ""),
                        item.get("文案", ""),
                        item.get("图片地址", ""),
                        item.get("本地图片", ""),
                        row.get("同名", ""),
                        row.get("可用物料", ""),
                    ]
                )
        wb.save(xlsx_path)
    except Exception:
        xlsx_path = csv_path
    if mysql_cfg:
        try:
            n = save_ads_to_mysql(
                mysql_rows if mysql_rows is not None else rows, stamp, mysql_cfg
            )
            if not mysql_quiet:
                print(
                    f"MySQL: {mysql_cfg['user']}@{mysql_cfg['host']}/{mysql_cfg['database']} "
                    f"已写入 {n} 条广告"
                )
        except Exception as exc:
            print(f"MySQL 写入失败（CSV 已保存）：{exc}")
    return csv_path, xlsx_path, one_path


def human_sleep(span: tuple[float, float], reason: str = "") -> None:
    sec = random.uniform(*span)
    if reason:
        print(f"    …等待 {sec:.1f}s（{reason}）")
    time.sleep(sec)


def _kill_crawler_chrome() -> None:
    """只关掉占用爬虫 profile 的 Chrome，不动上线用的 .browser_profile。"""
    marker = str(PROFILE_DIR.resolve())
    ps = (
        "$marker = '" + marker.replace("'", "''") + "'; "
        "Get-CimInstance Win32_Process -Filter \"Name='chrome.exe'\" | ForEach-Object { "
        "  if ($_.CommandLine -and $_.CommandLine.Contains($marker)) { "
        "    Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue "
        "  } "
        "}"
    )
    try:
        subprocess.run(
            ["powershell", "-NoProfile", "-Command", ps],
            capture_output=True,
            text=True,
            timeout=15,
        )
    except Exception:
        pass


def _clean_crawler_profile_locks() -> None:
    for name in (
        "SingletonLock",
        "SingletonCookie",
        "SingletonSocket",
        "DevToolsActivePort",
        "lockfile",
    ):
        path = PROFILE_DIR / name
        try:
            if path.exists():
                path.unlink()
        except Exception:
            pass


def create_driver(show: bool, headers: dict[str, str] | None = None):
    from selenium import webdriver
    from selenium.webdriver.chrome.options import Options
    from selenium.webdriver.chrome.service import Service

    headers = dict(headers or next_headers())
    ua = headers.get("User-Agent") or HEADER_POOL.peek_ua()
    PROFILE_DIR.mkdir(parents=True, exist_ok=True)
    _kill_crawler_chrome()
    time.sleep(1.0)
    _clean_crawler_profile_locks()
    options = Options()
    options.add_argument(f"--user-data-dir={PROFILE_DIR}")
    options.add_argument("--profile-directory=Default")
    options.add_argument("--window-size=1440,960")
    options.add_argument("--remote-debugging-port=0")
    options.add_argument("--disable-blink-features=AutomationControlled")
    options.add_argument("--no-first-run")
    options.add_argument("--no-default-browser-check")
    options.add_argument("--hide-crash-restore-bubble")
    options.add_argument("--mute-audio")
    options.add_argument("--log-level=3")
    options.add_argument("--lang=zh-CN")
    options.add_argument(f"--user-agent={ua}")
    options.add_experimental_option("excludeSwitches", ["enable-automation", "enable-logging"])
    options.add_experimental_option("useAutomationExtension", False)
    if not show:
        options.add_argument("--headless=new")
        options.add_argument("--disable-gpu")
        options.add_argument("--disable-software-rasterizer")
        options.add_argument("--window-position=-2400,-2400")
    options.page_load_strategy = "eager"
    last_err: Exception | None = None
    if CHROMEDRIVER.exists():
        try:
            return _tune_driver(
                webdriver.Chrome(options=options, service=Service(str(CHROMEDRIVER))),
                headers,
            )
        except Exception as exc:
            last_err = exc
            _kill_crawler_chrome()
            time.sleep(1.0)
            _clean_crawler_profile_locks()
    try:
        return _tune_driver(webdriver.Chrome(options=options), headers)
    except Exception as exc:
        last_err = exc
        raise RuntimeError(f"无法启动 Chrome：{last_err}") from exc


def _tune_driver(driver, headers: dict[str, str] | None = None):
    driver.set_page_load_timeout(PAGE_TIMEOUT)
    driver.set_script_timeout(20)
    try:
        driver.command_executor.set_timeout(COMMAND_TIMEOUT)
    except Exception:
        pass
    apply_browser_headers(driver, headers)
    return driver


def _browser_dead(exc: BaseException) -> bool:
    msg = str(exc).lower()
    return any(
        s in msg
        for s in (
            "read timed out",
            "httpconnectionpool",
            "max retries exceeded",
            "invalid session id",
            "chrome not reachable",
            "disconnected",
            "no such window",
            "target window already closed",
            "session deleted",
            "connection refused",
            "failed to establish a new connection",
            "devtoolsactiveport",
            "unable to connect",
            "timeout",
        )
    )


def close_driver(driver) -> None:
    if driver is None:
        return
    try:
        driver.quit()
    except Exception:
        pass
    time.sleep(1.2)


def reopen_driver(driver, show: bool, headers: dict[str, str] | None = None):
    close_driver(driver)
    return create_driver(show, headers=headers)


def _clear_browser_cookies(driver) -> None:
    try:
        driver.execute_cdp_cmd("Network.clearBrowserCookies", {})
    except Exception:
        try:
            driver.delete_all_cookies()
        except Exception:
            pass


def rotate_and_refetch(driver, keyword: str, page_index: int, headed: bool):
    """验证码后换一组请求头、清 cookie、重启浏览器，再抓同一页。"""
    headers = next_headers()
    ua = headers.get("User-Agent") or HEADER_POOL.peek_ua()
    print(f"    轮换请求头再访问：{ua[:72]}…")
    driver = reopen_driver(driver, headed, headers=headers)
    _clear_browser_cookies(driver)
    html = fetch_search_html(driver, keyword, page_index, rotate_headers=False)
    return driver, html


def wait_user_pass_captcha(driver, timeout: int = CAPTCHA_WAIT) -> bool:
    deadline = time.time() + timeout
    print(f"    请在弹出的浏览器里完成搜狗验证（{timeout}秒内），通过后会自动继续。")
    last_say = timeout
    clear = 0
    while time.time() < deadline:
        left = int(deadline - time.time())
        if last_say - left >= 30:
            print(f"    …还在等验证，剩余 {left}s")
            last_say = left
        try:
            html = driver.page_source or ""
            url = driver.current_url or ""
        except Exception:
            time.sleep(1.2)
            continue
        if page_looks_like_captcha(html, url):
            clear = 0
        else:
            clear += 1
            if clear >= 2:
                print("    验证已通过")
                return True
        time.sleep(1.2)
    print("    等待验证超时")
    return False


def fetch_search_html(
    driver,
    keyword: str,
    page_index: int,
    *,
    rotate_headers: bool = True,
) -> str:
    from selenium.webdriver.common.by import By
    from selenium.webdriver.support.ui import WebDriverWait

    url = build_search_url(keyword, page_index)
    if rotate_headers:
        apply_browser_headers(driver)
    driver.set_page_load_timeout(PAGE_TIMEOUT)
    driver.get(url)
    try:
        WebDriverWait(driver, FETCH_WAIT).until(
            lambda d: "window.__biz_render(" in (d.page_source or "")
            or bool(d.find_elements(By.CSS_SELECTOR, '[id^="ad_result_page"]'))
            or bool(d.find_elements(By.CSS_SELECTOR, ".results"))
        )
    except Exception:
        pass
    try:
        driver.execute_script("window.scrollTo(0, 600);")
    except Exception:
        pass
    time.sleep(0.8)
    html = driver.page_source or ""
    if page_looks_like_captcha(html, driver.current_url or url):
        raise CaptchaPage("搜狗验证码")
    return html


def crawl_jobs(
    jobs: list[dict[str, str]],
    pages: int,
    show: bool,
    download_images: bool,
    mysql_cfg: dict[str, Any] | None = None,
) -> list[dict[str, Any]]:
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    headed = show
    driver = create_driver(headed)
    print(
        f"请求头池 {len(HEADER_POOL)} 组轮换，当前 UA: {HEADER_POOL.peek_ua()[:72]}…"
    )
    all_rows: list[dict[str, Any]] = []
    captcha_streak = 0
    death_streak = 0
    stopped = False
    try:
        last_product = ""
        for i, job in enumerate(jobs, 1):
            if stopped:
                break
            product = job["产品名"]
            keyword = job["搜索词"]
            landing = job.get("我方落地页") or ""
            if last_product and last_product != product:
                human_sleep(PRODUCT_DELAY, "产品间隔")
            last_product = product
            print(f"\n[{i}/{len(jobs)}] {product} / {keyword}")
            keyword_rows: list[dict[str, Any]] = []
            for page_index in range(pages):
                page_no = page_index + 1
                html = None
                try:
                    html = fetch_search_html(driver, keyword, page_index)
                    captcha_streak = 0
                    death_streak = 0
                except CaptchaPage:
                    retry_ok = False
                    for retry_i in range(1, CAPTCHA_HEADER_RETRIES + 1):
                        print(
                            f"  第{page_no}页验证码，轮换请求头再访问一次"
                            f"（{retry_i}/{CAPTCHA_HEADER_RETRIES}）"
                        )
                        try:
                            driver, html = rotate_and_refetch(
                                driver, keyword, page_index, headed
                            )
                            captcha_streak = 0
                            death_streak = 0
                            retry_ok = True
                            print(f"  第{page_no}页换头后访问成功")
                            break
                        except CaptchaPage:
                            html = None
                            continue
                        except Exception as retry_exc:
                            html = None
                            print(f"  第{page_no}页换头重试失败：{retry_exc}")
                            if _browser_dead(retry_exc):
                                try:
                                    driver = reopen_driver(driver, headed)
                                except Exception:
                                    pass
                            break
                    if not retry_ok:
                        captcha_streak += 1
                        if captcha_streak <= CAPTCHA_SKIP_MAX:
                            print(f"  第{page_no}页换头后仍是验证码，先跳过")
                            keyword_rows.append(empty_ad_row(product, keyword, page_no, landing))
                            continue
                        print(f"  第{page_no}页连续验证码，跳不过，需要人工过一次")
                        if not headed:
                            driver = reopen_driver(driver, True)
                            headed = True
                        try:
                            apply_browser_headers(driver)
                            driver.get(build_search_url(keyword, page_index))
                        except Exception:
                            pass
                        if not wait_user_pass_captcha(driver):
                            print("  验证码过不去，已保存当前结果，后面任务停止")
                            keyword_rows.append(empty_ad_row(product, keyword, page_no, landing))
                            stopped = True
                            break
                        if not show:
                            driver = reopen_driver(driver, False)
                            headed = False
                        try:
                            html = fetch_search_html(driver, keyword, page_index)
                            captcha_streak = 0
                            death_streak = 0
                        except CaptchaPage:
                            print("  验证后仍是验证码，已保存当前结果，后面任务停止")
                            keyword_rows.append(empty_ad_row(product, keyword, page_no, landing))
                            stopped = True
                            break
                except Exception as exc:
                    if _browser_dead(exc) and death_streak < MAX_DRIVER_RESTARTS:
                        death_streak += 1
                        print(
                            f"  第{page_no}页浏览器断了，正在重启"
                            f"（{death_streak}/{MAX_DRIVER_RESTARTS}）…"
                        )
                        try:
                            driver = reopen_driver(driver, headed)
                            html = fetch_search_html(driver, keyword, page_index)
                            captcha_streak = 0
                            death_streak = 0
                        except CaptchaPage:
                            print(f"  第{page_no}页重启后遇到验证码，轮换请求头再访问一次")
                            try:
                                driver, html = rotate_and_refetch(
                                    driver, keyword, page_index, headed
                                )
                                captcha_streak = 0
                                death_streak = 0
                            except CaptchaPage:
                                print(f"  第{page_no}页换头后仍是验证码，本页先跳过")
                                continue
                            except Exception as exc2:
                                print(f"  第{page_no}页换头重试失败：{exc2}")
                                continue
                        except Exception as exc2:
                            print(f"  第{page_no}页重启后仍失败：{exc2}")
                            if _browser_dead(exc2):
                                death_streak += 1
                            if death_streak >= MAX_DRIVER_RESTARTS:
                                print("  浏览器连续断线，已保存当前结果，后面任务停止")
                                stopped = True
                                break
                            continue
                    elif _browser_dead(exc):
                        print("  浏览器连续断线，已保存当前结果，后面任务停止")
                        stopped = True
                        break
                    else:
                        print(f"  第{page_no}页失败：{exc}")
                        keyword_rows.append(empty_ad_row(product, keyword, page_no, landing))
                        continue
                if html is None:
                    continue
                ads = extract_ads_from_html(html, product, keyword, page_no, landing)
                if not ads:
                    ads = [empty_ad_row(product, keyword, page_no, landing)]
                    print(f"  第{page_no}页：无广告")
                else:
                    print(f"  第{page_no}页：{len(ads)} 条")
                keyword_rows.extend(ads)
            if download_images:
                save_product_images(keyword_rows, product)
            all_rows.extend(keyword_rows)
            save_results(
                all_rows,
                stamp,
                mysql_cfg=mysql_cfg,
                mysql_quiet=True,
                mysql_rows=keyword_rows,
            )
            if not stopped:
                human_sleep(KEYWORD_DELAY, "搜索词间隔")
    finally:
        close_driver(driver)
    csv_path, xlsx_path, one_path = save_results(all_rows, stamp, mysql_cfg=mysql_cfg)
    print(f"\n完成，共 {len(all_rows)} 条")
    print(f"CSV  : {csv_path}")
    print(f"Excel: {xlsx_path}")
    print(f"1v1  : {one_path}")
    print(f"图片 : {IMAGE_DIR}（仅同名可用物料；前台图 1280x720，1v1图 800x800）")
    return all_rows


def offline_test(
    html_path: Path,
    product: str,
    landing: str,
    download_images: bool,
    mysql_cfg: dict[str, Any] | None = None,
) -> None:
    html = html_path.read_text(encoding="utf-8", errors="replace")
    rows = extract_ads_from_html(html, product, product, own_landing=landing)
    print(f"离线解析 {html_path.name}：{len(rows)} 条广告")
    same = sum(1 for r in rows if r["同名"] == "是")
    usable = sum(1 for r in rows if r.get("可用物料") == "是")
    print(f"同名 {same} 条，可用物料 {usable} 条")
    for i, row in enumerate(rows, 1):
        ones = row.get("_1v1") or parse_1v1_field(row.get("1v1图文") or "")
        print(f"\n[{i}] {row['创意标题']}")
        print(f"    描述: {(row['创意描述'] or '')[:70]}")
        print(f"    公司: {row['公司']}")
        print(f"    短子链: {row.get('短子链') or '-'}")
        print(f"    长子链: {(row.get('长子链') or '-')[:80]}")
        print(f"    1v1: {len(ones)} 组")
        for item in ones:
            print(f"      - {item.get('文案') or '(无文案)'} | {(item.get('图片地址') or '')[:70]}")
        print(f"    落地: {row['广告落地页']}")
        print(
            f"    侧边图: {len(row.get('_side') or [])} 张  "
            f"同名={row['同名']} 可用={row.get('可用物料')}"
        )
    if download_images:
        save_product_images(rows, product)
        saved = [r["本地图片"] for r in rows if r.get("本地图片")]
        print(f"\n已下载同名图片到 {IMAGE_DIR}，{len(saved)} 条有本地文件")
    if rows:
        csv_path, xlsx_path, one_path = save_results(rows, "offline", mysql_cfg=mysql_cfg)
        print(f"已写出: {csv_path}")
        print(f"已写出: {one_path}")
        if xlsx_path != csv_path:
            print(f"已写出: {xlsx_path}")


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="搜狗搜索前台广告爬虫")
    parser.add_argument("--product", action="append", default=[], help="产品名，可重复")
    parser.add_argument("--products", type=Path, default=DEFAULT_PRODUCTS, help="产品名单 xlsx")
    parser.add_argument(
        "--status",
        default=None,
        help="产品状态筛选（启用/禁用）；默认启用且上线次数为 0；空字符串表示全部",
    )
    parser.add_argument("--keywords", default="", help="逗号分隔搜索词，覆盖词配置模板")
    parser.add_argument("--keywords-file", type=Path, help="搜索词表：xlsx/csv/txt，可含产品名、落地页列")
    parser.add_argument(
        "--keyword-config",
        type=Path,
        default=DEFAULT_KEYWORD_CONFIG,
        help="搜索词模板，默认 词配置.csv，用 {产品名} 占位",
    )
    parser.add_argument("--config", type=Path, default=DEFAULT_CONFIG, help="我方落地页表，默认 config.xlsx")
    parser.add_argument("--pages", type=int, default=MAX_PAGES, help="每个搜索词抓几页，默认 3")
    parser.add_argument(
        "--resume",
        action="store_true",
        help="接着上次继续：跳过 CSV/MySQL 里已经抓满页数的搜索词",
    )
    parser.add_argument("--show", action="store_true", help="显示浏览器（默认无窗口后台跑）")
    parser.add_argument("--no-images", action="store_true", help="不下载图片")
    parser.add_argument("--mysql", action="store_true", help="把结果写入本地 MySQL（有 mysql.json 时默认就会写）")
    parser.add_argument("--no-mysql", action="store_true", help="不写 MySQL，只留 CSV/Excel")
    parser.add_argument("--mysql-host", default="", help="MySQL 主机，默认 127.0.0.1")
    parser.add_argument("--mysql-port", type=int, default=0, help="MySQL 端口，默认 3306")
    parser.add_argument("--mysql-user", default="", help="MySQL 用户，默认 root")
    parser.add_argument("--mysql-password", default="", help="MySQL 密码")
    parser.add_argument("--mysql-database", default="", help="库名，默认 sogou_ads")
    parser.add_argument(
        "--mysql-import",
        type=Path,
        help="把已有 CSV 导入 MySQL，不爬取。可配同目录 *_1v1.csv",
    )
    parser.add_argument(
        "--offline-test",
        type=Path,
        nargs="?",
        const=DEFAULT_HTML_SAMPLE,
        help="用本地搜狗搜索页 HTML 验证解析，不访问网络",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    extra = [w.strip() for w in re.split(r"[,，、;；]", args.keywords or "") if w.strip()]
    landing_map = load_landing_map(args.config)
    mysql_enabled = True if args.mysql or args.mysql_import else (False if args.no_mysql else None)
    mysql_cfg = load_mysql_config(
        enabled=mysql_enabled,
        host=args.mysql_host,
        port=args.mysql_port,
        user=args.mysql_user,
        password=args.mysql_password,
        database=args.mysql_database,
    )
    if args.mysql_import is not None:
        if mysql_cfg is None:
            raise SystemExit("导入 MySQL 需要 mysql.json 或 --mysql --mysql-user/--mysql-password")
        one_csv = args.mysql_import.with_name(
            args.mysql_import.stem + "_1v1" + args.mysql_import.suffix
        )
        n = import_ads_csv(args.mysql_import, mysql_cfg, one_csv if one_csv.exists() else None)
        print(
            f"已导入 {n} 条到 {mysql_cfg['user']}@{mysql_cfg['host']}/{mysql_cfg['database']}"
        )
        return

    products = list(args.product)
    use_catalog = False
    try:
        from catalog_db import catalog_ready

        use_catalog = catalog_ready()
    except Exception:
        use_catalog = False
    if not products and (args.products.exists() or use_catalog) and args.offline_test is None:
        status = (
            "启用"
            if args.status is None
            else (args.status or "").strip() or None
        )
        products = load_product_list(
            args.products,
            status_filter=status,
            max_upload_count=0 if args.status is None else None,
        )

    if args.offline_test is not None:
        product = products[0] if products else "打字通"
        offline_test(
            args.offline_test,
            product,
            lookup_landing(landing_map, product),
            download_images=not args.no_images,
            mysql_cfg=mysql_cfg,
        )
        return

    if not products and not args.keywords_file:
        raise SystemExit(
            "没有产品。请加 --product，或启用产品并确认上线次数为 0。"
        )

    jobs = load_jobs(
        products,
        extra,
        args.keywords_file,
        args.keyword_config,
        landing_map,
    )
    if not jobs:
        raise SystemExit("没有可抓的搜索词。")
    if args.resume:
        jobs = skip_finished_jobs(jobs, max(1, args.pages), mysql_cfg)
        if not jobs:
            raise SystemExit("续跑：任务都已抓完。")
    print(
        f"任务 {len(jobs)} 条，每词 {args.pages} 页；"
        f"搜索词来自 {args.keyword_config.name}；落地页来自 {args.config.name}；"
        f"{'有窗' if args.show else '后台无窗口'}"
        + (
            f"；MySQL {mysql_cfg['host']}/{mysql_cfg['database']}"
            if mysql_cfg
            else ""
        )
    )
    crawl_jobs(
        jobs,
        pages=max(1, args.pages),
        show=args.show,
        download_images=not args.no_images,
        mysql_cfg=mysql_cfg,
    )


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\n已中断")
        sys.exit(130)
