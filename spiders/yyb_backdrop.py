"""
腾讯应用宝软件截图爬虫：读取 产品名.csv，进入详情页抓取预览截图。

流程:
  1. 访问 https://sj.qq.com/search?q={产品名} 搜索
  2. 解析 SearchList_gameCard 中 href="/appdetail/{pkgname}" → 详情页
  3. 从 __NEXT_DATA__ / 页面 HTML 提取 previewItemsWithDimension、snap_shots
  4. 保存到 assets/images/{产品名}软件图.png（多图时追加 _2、_3 …）

用法:
  python backdrop_spider.py
  python backdrop_spider.py --csv ../产品名.csv
"""
from __future__ import annotations

import argparse
import csv
import io
import json
import os
import re
import sys
import time
import urllib.parse
import urllib.request

from asset_paths import IMAGE_DIR, ROOT
from spiders.lenovo_logo import (  # noqa: E402
    DEFAULT_CSV,
    REQUEST_TIMEOUT,
    USER_AGENT,
    _name_score,
    read_product_names,
    safe_filename,
)

YYB_HOME = "https://sj.qq.com/"
YYB_SEARCH = "https://sj.qq.com/search?q={query}"

SCRIPT_DIR = str(ROOT)
OUTPUT_DIR = str(IMAGE_DIR)
FAIL_CSV = str(ROOT / "logs" / "爬取失败_应用宝软件图.csv")

_search_card_re = re.compile(
    r'href="(/appdetail/[^"]+)"[^>]*class="SearchList_gameCard[^"]*"'
    r'.*?<div title="([^"]+)" class="GameCard_name___MG5g">',
    re.I | re.S,
)
_search_card_loose_re = re.compile(
    r'href="(/appdetail/[^"#?]+)"[^>]*class="SearchList_gameCard',
    re.I,
)
_search_name_re = re.compile(
    r'class="GameCard_name___MG5g">([^<]+)</div>',
    re.I,
)
_simple_game_card_re = re.compile(
    r'href="(/appdetail/[^"#?]+)"[^>]*class="[^"]*SimpleGameCard[^"]*"'
    r'.*?title="([^"]+)"\s+class="SimpleGameCard_name__',
    re.I | re.S,
)
_SEARCH_CARD_PRIORITY = (
    "YYB_HOME_SEARCH_NORMAL_GAME",
    "YYB_HOME_SEARCH_WECHAT_GAME",
    "YYB_HOME_SEARCH_CLOUD_GAME",
    "YYB_HOME_SEARCH_SIMILAR_APP_LIST",
)
_preview_img_re = re.compile(
    r'alt="精彩截图[^"]*"[^>]*src="([^"]+)"|src="([^"]+)"[^>]*alt="精彩截图',
    re.I,
)
_ma_pic_re = re.compile(
    r"https://pp\.myapp\.com/ma_pic2/[^\"'\s>]+",
    re.I,
)


def normalize_url(url: str) -> str:
    url = url.strip()
    if url.startswith("//"):
        return "https:" + url
    if url.startswith("/"):
        return urllib.parse.urljoin(YYB_HOME, url)
    return url


def fetch_html(url: str) -> str:
    req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT})
    with urllib.request.urlopen(req, timeout=REQUEST_TIMEOUT) as resp:
        return resp.read().decode("utf-8", "replace")


def parse_next_data(html: str) -> dict | None:
    match = re.search(r'<script id="__NEXT_DATA__"[^>]*>(.*?)</script>', html, re.S)
    if not match:
        return None
    try:
        return json.loads(match.group(1))
    except json.JSONDecodeError:
        return None


def _append_search_card(cards: list[dict], seen: set[str], href: str, name: str) -> None:
    href = href.strip()
    name = name.strip()
    if not href.startswith("/appdetail/") or not name or href in seen:
        return
    seen.add(href)
    cards.append({"softName": name, "href": href})


def parse_search_cards_from_next(next_data: dict | None) -> list[dict]:
    """从搜索页 __NEXT_DATA__ 的 dynamicCardResponse 提取结果卡片（含微信小游戏）。"""
    if not next_data:
        return []

    components = (
        ((next_data.get("props") or {}).get("pageProps") or {})
        .get("dynamicCardResponse", {})
        .get("data", {})
        .get("components")
        or []
    )
    by_id: dict[str, list] = {}
    for comp in components:
        data = comp.get("data") or {}
        card_id = str(comp.get("cardId") or data.get("cardid") or "")
        items = data.get("itemData") or []
        if card_id and items:
            by_id[card_id] = items

    cards: list[dict] = []
    seen: set[str] = set()
    for card_id in _SEARCH_CARD_PRIORITY:
        for item in by_id.get(card_id) or []:
            if not isinstance(item, dict):
                continue
            pkg = str(item.get("pkg_name") or item.get("pkgname") or "").strip()
            name = str(item.get("name") or item.get("appname") or "").strip()
            if pkg:
                _append_search_card(cards, seen, f"/appdetail/{pkg}", name)

    return cards


def parse_search_cards(html: str, next_data: dict | None = None) -> list[dict]:
    cards: list[dict] = []
    seen: set[str] = set()

    for item in parse_search_cards_from_next(next_data):
        _append_search_card(cards, seen, item["href"], item["softName"])

    for match in _search_card_re.finditer(html):
        _append_search_card(cards, seen, match.group(1), match.group(2))

    for match in _simple_game_card_re.finditer(html):
        _append_search_card(cards, seen, match.group(1), match.group(2))

    if cards:
        return cards

    hrefs = _search_card_loose_re.findall(html)
    names = _search_name_re.findall(html)
    for href, name in zip(hrefs, names):
        _append_search_card(cards, seen, href, name)

    return cards


def pick_best_yyb_app(product_name: str, apps: list[dict], min_score: int = 50) -> dict | None:
    """应用宝搜索结果已按相关度排序，取第一个达标的卡片。"""
    for app in apps:
        name = str(app.get("softName") or "").strip()
        if not name:
            continue
        if _name_score(product_name, name) >= min_score:
            return app
    return None


def search_yyb_detail_href(product_name: str) -> str | None:
    """通过 https://sj.qq.com/search?q={产品名} 搜索并返回 /appdetail/{pkgname}。"""
    query = product_name.strip()
    search_url = YYB_SEARCH.format(query=urllib.parse.quote(query))
    print(f"  访问搜索页: {search_url}")

    cards: list[dict] = []
    try:
        html = fetch_html(search_url)
        next_data = parse_next_data(html)
        cards = parse_search_cards(html, next_data)
        if cards:
            print(f"  搜索页 GameCard：{len(cards)} 条")
    except Exception as exc:
        print(f"  ⚠️  搜索页访问失败：{exc}")

    if not cards:
        return None

    app = pick_best_yyb_app(query, cards, min_score=50)
    if not app:
        app = pick_best_yyb_app(query, cards, min_score=30)
        if app:
            print(f"  ↩️  宽松匹配：{app.get('softName')}")
    if not app:
        return None

    href = str(app.get("href") or "").strip()
    if not href.startswith("/appdetail/"):
        return None

    soft_name = str(app.get("softName") or "")
    print(f"  匹配：{soft_name} → {href}")
    return href


def is_capture_image_url(url: str) -> bool:
    url = normalize_url(url)
    if not url.startswith("http"):
        return False
    lower = url.lower()
    if "/ma_icon/" in lower or "/logo/" in lower:
        return False
    if "pp.myapp.com/ma_pic" in lower:
        return True
    if "yyb-minigame-cdn.myapp.com/image/" in lower:
        return True
    if not lower.endswith((".png", ".jpg", ".jpeg", ".gif", ".webp")):
        # 应用宝 wupload 等 CDN 截图常无扩展名，如 .../0
        if not any(
            m in lower
            for m in (
                "static.pc.yyb.qq.com/wupload",
                "static.sj.qq.com/wupload",
                "cms.myapp.com/wupload",
                "file.myqcloud.com/img/",
            )
        ):
            return False
    markers = (
        "static.pc.yyb.qq.com/wupload",
        "static.sj.qq.com/wupload",
        "cms.myapp.com/wupload",
        "file.myqcloud.com/img/",
    )
    return any(m in lower for m in markers)


def extract_urls_from_snap_shots(value: str) -> list[str]:
    urls: list[str] = []
    for part in value.split(","):
        url = normalize_url(part.strip())
        if is_capture_image_url(url):
            urls.append(url)
    return urls


def extract_capture_urls_from_next(next_data: dict | None) -> list[str]:
    if not next_data:
        return []

    page_props = (next_data.get("props") or {}).get("pageProps") or {}
    urls: list[str] = []
    seen: set[str] = set()

    def add(url: str) -> None:
        url = normalize_url(url)
        if is_capture_image_url(url) and url not in seen:
            seen.add(url)
            urls.append(url)

    context = page_props.get("context") or {}
    for item in context.get("previewItemsWithDimension") or []:
        if isinstance(item, dict):
            add(str(item.get("image") or ""))

    if urls:
        return urls

    components = (
        ((page_props.get("dynamicCardResponse") or {}).get("data") or {}).get("components") or []
    )
    for comp in components:
        data = comp.get("data") or {}
        card_id = str(comp.get("cardId") or data.get("cardid") or "")
        if card_id != "yybn_game_basic_info":
            continue
        for item in data.get("itemData") or []:
            if not isinstance(item, dict):
                continue
            for url in extract_urls_from_snap_shots(str(item.get("snap_shots") or "")):
                add(url)
            audited = str(item.get("audited_snapshots") or "")
            for url in extract_urls_from_snap_shots(audited):
                add(url)
        break

    return urls


def parse_preview_images_from_html(html: str) -> list[str]:
    urls: list[str] = []
    seen: set[str] = set()

    for match in _preview_img_re.finditer(html):
        url = normalize_url(match.group(1) or match.group(2) or "")
        if is_capture_image_url(url) and url not in seen:
            seen.add(url)
            urls.append(url)

    if urls:
        return urls

    for url in _ma_pic_re.findall(html):
        url = normalize_url(url)
        if is_capture_image_url(url) and url not in seen:
            seen.add(url)
            urls.append(url)

    return urls


def extract_capture_urls(detail_html: str) -> list[str]:
    next_data = parse_next_data(detail_html)
    urls = extract_capture_urls_from_next(next_data)
    if urls:
        return urls
    return parse_preview_images_from_html(detail_html)


def download_file(url: str) -> bytes | None:
    try:
        req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT})
        with urllib.request.urlopen(req, timeout=REQUEST_TIMEOUT) as resp:
            data = resp.read()
        if len(data) > 15 * 1024 * 1024:
            return None
        return data
    except Exception:
        return None


def save_capture_images(product_name: str, urls: list[str], output_dir: str) -> list[str]:
    os.makedirs(output_dir, exist_ok=True)
    base = safe_filename(product_name)
    saved: list[str] = []

    for old in os.listdir(output_dir):
        if old.startswith(f"{base}软件图"):
            try:
                os.remove(os.path.join(output_dir, old))
            except OSError:
                pass

    for idx, url in enumerate(urls):
        data = download_file(url)
        if not data:
            print(f"  ❌ 下载失败：{url}")
            continue

        filename = f"{base}软件图.png" if idx == 0 else f"{base}软件图_{idx + 1}.png"
        path = os.path.join(output_dir, filename)

        try:
            from PIL import Image

            im = Image.open(io.BytesIO(data))
            im.load()
            if im.mode not in ("RGB", "RGBA"):
                im = im.convert("RGBA")
            im.save(path, "PNG")
        except Exception:
            with open(path, "wb") as f:
                f.write(data)

        saved.append(path)
        print(f"  ✅ {filename} ← {url}")

    return saved


def write_failures_csv(failures: list[tuple[str, str]], csv_path: str) -> None:
    with open(csv_path, "w", encoding="utf-8-sig", newline="") as f:
        writer = csv.writer(f)
        writer.writerow(["产品名", "失败原因"])
        for name, reason in failures:
            writer.writerow([name, reason])


def crawl_backdrops(
    csv_path: str = DEFAULT_CSV,
    output_dir: str = OUTPUT_DIR,
    fail_csv_path: str = FAIL_CSV,
) -> dict[str, list[str]]:
    products = read_product_names(csv_path)
    if not products:
        print(f"❌ CSV 中没有有效产品名：{csv_path}")
        return {}

    print(f"📋 共 {len(products)} 个产品 → 腾讯应用宝软件图")
    print(f"📂 输出目录：{os.path.abspath(output_dir)}")

    result: dict[str, list[str]] = {}
    failures: list[tuple[str, str]] = []

    for idx, name in enumerate(products, start=1):
        print(f"\n[{idx}/{len(products)}] {name}")
        detail_href = search_yyb_detail_href(name)
        if not detail_href:
            print(f"  ⚠️  未找到详情页：{name}")
            failures.append((name, "未找到详情页"))
            continue

        detail_url = urllib.parse.urljoin(YYB_HOME, detail_href)
        print(f"  落地页: {detail_url}")

        detail_html = ""
        try:
            detail_html = fetch_html(detail_url)
        except Exception as exc:
            print(f"  ⚠️  落地页 HTML 获取失败：{exc}")
            failures.append((name, "详情页获取失败"))
            continue

        urls = extract_capture_urls(detail_html)
        if not urls:
            print(f"  ⚠️  未找到预览软件图：{name}")
            failures.append((name, "未找到软件图"))
            continue

        print(f"  🖼️  共 {len(urls)} 张软件图")
        paths = save_capture_images(name, urls, output_dir)
        if not paths:
            failures.append((name, "软件图下载失败"))
            continue

        result[name] = paths
        time.sleep(0.8)

    if failures:
        write_failures_csv(failures, fail_csv_path)
        print(f"\n📝 失败 {len(failures)} 个，已写入：{os.path.abspath(fail_csv_path)}")
    elif os.path.isfile(fail_csv_path):
        try:
            os.remove(fail_csv_path)
        except OSError:
            pass

    print(f"\n🕷️  爬取完成：成功 {len(result)}/{len(products)} 个产品")
    return result


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="腾讯应用宝详情页软件图爬虫")
    parser.add_argument("--csv", default=DEFAULT_CSV, help="产品名 CSV（默认: 项目根目录 产品名.csv）")
    parser.add_argument("--output", default=OUTPUT_DIR, help="图片输出目录（默认: assets/images/）")
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    result = crawl_backdrops(args.csv, args.output)
    return 0 if result else 1


if __name__ == "__main__":
    sys.exit(main())
