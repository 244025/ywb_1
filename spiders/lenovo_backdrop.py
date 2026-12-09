"""
联想应用商店软件截图爬虫：读取 产品名.csv，进入详情页抓取 swiper 软件图。

流程:
  1. 访问 https://lestore.lenovo.com/search?k={产品名} 搜索
  2. 匹配 BlockCard / 搜索接口 → 得到 /detail/{softId} 落地页
  3. 抓取 captureFileList（与页面 swiper-wrapper 中软件截图一致）
  4. 保存到 assets/images/{产品名}软件图.png（多图时追加 _2、_3 …）

用法:
  python backdrop_spider.py
  python backdrop_spider.py --csv ../产品名.csv
"""
from __future__ import annotations

import argparse
import csv
import io
import os
import re
import sys
import time
import urllib.parse
import urllib.request

from asset_paths import IMAGE_DIR, ROOT
from spiders.lenovo_logo import (  # noqa: E402
    DEFAULT_CSV,
    LESTORE_HOME,
    REQUEST_TIMEOUT,
    USER_AGENT,
    post_lestore_api,
    read_product_names,
    safe_filename,
    search_lenovo_detail_href,
)

SCRIPT_DIR = str(ROOT)
OUTPUT_DIR = str(IMAGE_DIR)
FAIL_CSV = str(ROOT / "logs" / "爬取失败_联想软件图.csv")
DETAIL_API = "/api/webstorecontents/app/details"

_swiper_img_re = re.compile(
    r'<div class="swiper-slide[^"]*"[^>]*>\s*<img class="img" src="([^"]+)"',
    re.I,
)
_capture_img_re = re.compile(
    r"https://lsw-fast\.lenovo\.com\.cn/appstore/[^\"'\s>]+\.(?:png|jpg|jpeg|gif|webp)",
    re.I,
)


def is_capture_image_url(url: str) -> bool:
    """联想软件截图 CDN：adp/img 与 normal/apps 等 appstore 路径。"""
    url = normalize_url(url)
    if not url.startswith("http"):
        return False
    if "lsw-fast.lenovo.com.cn/appstore/" not in url:
        return False
    lower = url.lower()
    return lower.endswith((".png", ".jpg", ".jpeg", ".gif", ".webp"))


def normalize_url(url: str) -> str:
    url = url.strip()
    if url.startswith("//"):
        return "https:" + url
    if url.startswith("./"):
        return urllib.parse.urljoin(LESTORE_HOME, url[2:])
    return url


def fetch_html(url: str) -> str:
    req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT})
    with urllib.request.urlopen(req, timeout=REQUEST_TIMEOUT) as resp:
        return resp.read().decode("utf-8", "replace")


def fetch_detail_data(soft_id: str, detail_href: str) -> dict | None:
    detail_url = urllib.parse.urljoin(LESTORE_HOME, detail_href)
    try:
        obj = post_lestore_api(
            DETAIL_API,
            {"softId": soft_id},
            referer=detail_url,
        )
    except Exception as exc:
        print(f"  ⚠️  详情 API 失败：{exc}")
        return None

    if obj.get("status") != 0:
        return None
    data = obj.get("data")
    return data if isinstance(data, dict) else None


def parse_swiper_images_from_html(html: str) -> list[str]:
    """解析落地页 HTML 中 swiper-wrapper 内的软件截图。"""
    urls: list[str] = []
    seen: set[str] = set()

    for match in _swiper_img_re.finditer(html):
        url = normalize_url(match.group(1))
        if is_capture_image_url(url) and url not in seen:
            seen.add(url)
            urls.append(url)

    if urls:
        return urls

    for url in _capture_img_re.findall(html):
        url = normalize_url(url)
        if is_capture_image_url(url) and url not in seen:
            seen.add(url)
            urls.append(url)
    return urls


def extract_capture_urls(detail_data: dict | None, detail_html: str) -> list[str]:
    urls: list[str] = []
    if detail_data:
        for item in detail_data.get("captureFileList") or []:
            url = normalize_url(str(item))
            if is_capture_image_url(url):
                urls.append(url)

    if urls:
        return urls

    return parse_swiper_images_from_html(detail_html)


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


def crawl_one_product(
    name: str,
    output_dir: str = OUTPUT_DIR,
) -> list[str]:
    """爬取单个产品的软件截图，供上线脚本缺图时调用。"""
    detail_href = search_lenovo_detail_href(name)
    if not detail_href:
        # 再试缩短名：去空格 / 去「版」后缀
        alt = re.sub(r"\s+", "", name)
        if alt != name:
            detail_href = search_lenovo_detail_href(alt)
        if not detail_href and name.endswith("版"):
            detail_href = search_lenovo_detail_href(name[:-1])
    if not detail_href:
        print(f"  ⚠️  未找到详情页：{name}")
        return []

    soft_id = detail_href.rsplit("/", 1)[-1]
    detail_url = urllib.parse.urljoin(LESTORE_HOME, detail_href)
    print(f"  落地页: {detail_url}")

    detail_data = fetch_detail_data(soft_id, detail_href)
    detail_html = ""
    try:
        detail_html = fetch_html(detail_url)
    except Exception as exc:
        print(f"  ⚠️  落地页 HTML 获取失败：{exc}")

    urls = extract_capture_urls(detail_data, detail_html)
    if not urls:
        print(f"  ⚠️  未找到 swiper 软件图：{name}")
        return []

    print(f"  🖼️  共 {len(urls)} 张软件图")
    return save_capture_images(name, urls, output_dir)


def crawl_backdrops(
    csv_path: str = DEFAULT_CSV,
    output_dir: str = OUTPUT_DIR,
    fail_csv_path: str = FAIL_CSV,
) -> dict[str, list[str]]:
    products = read_product_names(csv_path)
    if not products:
        print(f"❌ CSV 中没有有效产品名：{csv_path}")
        return {}

    print(f"📋 共 {len(products)} 个产品 → 联想应用商店软件图")
    print(f"📂 输出目录：{os.path.abspath(output_dir)}")

    result: dict[str, list[str]] = {}
    failures: list[tuple[str, str]] = []

    for idx, name in enumerate(products, start=1):
        print(f"\n[{idx}/{len(products)}] {name}")
        detail_href = search_lenovo_detail_href(name)
        if not detail_href:
            print(f"  ⚠️  未找到详情页：{name}")
            failures.append((name, "未找到详情页"))
            continue

        soft_id = detail_href.rsplit("/", 1)[-1]
        detail_url = urllib.parse.urljoin(LESTORE_HOME, detail_href)
        print(f"  落地页: {detail_url}")

        detail_data = fetch_detail_data(soft_id, detail_href)
        detail_html = ""
        try:
            detail_html = fetch_html(detail_url)
        except Exception as exc:
            print(f"  ⚠️  落地页 HTML 获取失败：{exc}")

        urls = extract_capture_urls(detail_data, detail_html)
        if not urls:
            print(f"  ⚠️  未找到 swiper 软件图：{name}")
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
    parser = argparse.ArgumentParser(description="联想应用商店详情页软件图爬虫")
    parser.add_argument("--csv", default=DEFAULT_CSV, help="产品名 CSV（默认: 项目根目录 产品名.csv）")
    parser.add_argument("--output", default=OUTPUT_DIR, help="图片输出目录（默认: assets/images/）")
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    result = crawl_backdrops(args.csv, args.output)
    return 0 if result else 1


if __name__ == "__main__":
    sys.exit(main())
