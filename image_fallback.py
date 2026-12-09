# -*- coding: utf-8 -*-
"""缺图兜底：应用宝 / 微软商店爬取 + AI 风格推广图合成。"""

from __future__ import annotations

import io
import json
import re
import urllib.parse
import urllib.request
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

from asset_paths import (
    LEGACY_LOGO_DIR,
    LOGO_DIR,
    adopt_file,
    ensure_asset_dirs,
)
from data_loader import product_key

# 对外兼容旧名 IMAGE3_DIR：现在指向本项目 assets/logos
IMAGE3_DIR = LOGO_DIR
USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/122.0.0.0 Safari/537.36"
)
REQUEST_TIMEOUT = 25


def _safe_name(name: str) -> str:
    return re.sub(r'[\\/:*?"<>|\s]+', "_", name).strip("_") or "product"


def _logo_in_folder(product: str, folder: Path, *, fuzzy: bool = False) -> Path | None:
    if not folder.exists():
        return None
    base = _safe_name(product)
    for name in (f"{base}_logo.png", f"{base}.png", f"{base}.gif", f"{product}.png"):
        path = folder / name
        if path.exists() and path.stat().st_size > 0:
            return path
    if not fuzzy:
        return None
    key = product_key(product)
    if not key:
        return None
    for path in sorted(folder.iterdir()):
        if path.suffix.lower() not in {".png", ".jpg", ".jpeg", ".gif", ".webp"}:
            continue
        stem_k = product_key(path.stem)
        if stem_k == key or stem_k == f"{key}logo":
            return path
    return None


def find_lenovo_logo(product: str) -> Path | None:
    """先查本项目 assets/logos，没有再从旧项目按精确文件名拷一份进来。"""
    ensure_asset_dirs()
    hit = _logo_in_folder(product, LOGO_DIR, fuzzy=True)
    if hit is not None:
        return hit
    legacy = _logo_in_folder(product, LEGACY_LOGO_DIR, fuzzy=False)
    if legacy is not None:
        dest = adopt_file(legacy, LOGO_DIR)
        print(f"  已从旧目录拷入 Logo：{dest.name}")
        return dest
    return None


def crawl_lenovo_logo_one(product: str) -> Path | None:
    """联想商店抓 Logo，保存到本项目 assets/logos。"""
    hit = find_lenovo_logo(product)
    if hit is not None:
        return hit
    try:
        from spiders.lenovo_logo import fetch_product_logo, save_product_copies
    except Exception as exc:
        print(f"  警告：无法导入联想 Logo 爬虫：{exc}")
        return None

    print(f"  联想商店抓 Logo：{product}")
    logo, reason = fetch_product_logo(product)
    if logo is None:
        print(f"  ⚠️  联想 Logo 失败：{reason or product}")
        return None

    ensure_asset_dirs()
    raw = LOGO_DIR / f"{_safe_name(product)}_logo.png"
    try:
        logo.frames[0].convert("RGBA").save(raw, "PNG")
    except Exception:
        raw = None
    try:
        save_product_copies(product, logo, str(LOGO_DIR))
    except Exception as exc:
        print(f"  警告：Logo 卡片保存失败：{exc}")
    if raw and raw.exists():
        print(f"  ✅ Logo 已保存：{raw}")
        return raw
    return find_lenovo_logo(product)


def _fetch(url: str) -> bytes | None:
    try:
        req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT})
        with urllib.request.urlopen(req, timeout=REQUEST_TIMEOUT) as resp:
            return resp.read()
    except Exception:
        return None


def _fetch_text(url: str) -> str:
    data = _fetch(url)
    if not data:
        return ""
    return data.decode("utf-8", "replace")


def _normalize_yyb_url(u: str) -> str:
    u = (u or "").strip().replace("\\u002F", "/").replace("\\/", "/").rstrip("\\").rstrip(")")
    if u.startswith("//"):
        u = "https:" + u
    return u


def _looks_like_yyb_icon(url: str) -> bool:
    lu = url.lower()
    if not lu.startswith("http"):
        return False
    if any(x in lu for x in ("/ma_pic", "snap_shot", "screenshot", "/wupload/", "preview")):
        return False
    return any(
        x in lu
        for x in (
            "/ma_icon/",
            "/logo/",
            "/icon/",
            "apkicon",
            "appicon",
            "iconurl",
        )
    ) or lu.endswith((".png", ".jpg", ".jpeg", ".webp")) and "icon" in lu


def _yyb_primary_icon_from_html(html: str) -> str | None:
    """详情页 yybn_game_basic_info.icon，避免误用相关推荐的图标。"""
    match = re.search(r'<script id="__NEXT_DATA__"[^>]*>(.*?)</script>', html, re.S)
    if not match:
        return None
    try:
        data = json.loads(match.group(1))
    except json.JSONDecodeError:
        return None
    comps = (
        (((data.get("props") or {}).get("pageProps") or {}).get("dynamicCardResponse") or {})
        .get("data")
        or {}
    ).get("components") or []
    for comp in comps:
        if not isinstance(comp, dict):
            continue
        block = comp.get("data") or {}
        cid = str(comp.get("cardId") or block.get("cardid") or "")
        if cid != "yybn_game_basic_info":
            continue
        for item in block.get("itemData") or []:
            if isinstance(item, dict) and item.get("icon"):
                u = _normalize_yyb_url(str(item.get("icon")))
                if u.startswith("http"):
                    return u
    return None


def _extract_yyb_icon_urls(html: str) -> list[str]:
    urls: list[str] = []
    seen: set[str] = set()

    def add(u: str) -> None:
        u = _normalize_yyb_url(u)
        if not _looks_like_yyb_icon(u) and "/ma_icon/" not in u.lower():
            # JSON 字段里的 icon 可能是无扩展名 CDN
            if not (
                u.startswith("http")
                and any(k in (u.lower()) for k in ("icon", "logo", "myapp.com"))
                and not any(x in u.lower() for x in ("/ma_pic", "snap", "/wupload/"))
            ):
                return
        if "/ma_pic" in u.lower() or "/wupload/" in u.lower():
            return
        if u in seen:
            return
        seen.add(u)
        urls.append(u)

    for pat in (
        r"https?://[^\"'\s>]+/ma_icon/[^\"'\s>]+",
        r"https?://pp\.myapp\.com/ma_icon/[^\"'\s>]+",
        r"https?://[^\"'\s>]+/(?:logo|icon)/[^\"'\s>]+\.(?:png|jpg|jpeg|webp)",
    ):
        for m in re.finditer(pat, html, re.I):
            add(m.group(0))
    for m in re.finditer(
        r'"(?:iconUrl|icon_url|logoUrl|logo_url|icon|apkIcon|appIcon|apk_icon)"\s*:\s*"(https?:[^"]+|//[^"]+)"',
        html,
        re.I,
    ):
        add(m.group(1))
    match = re.search(r'<script id="__NEXT_DATA__"[^>]*>(.*?)</script>', html, re.S)
    if match:
        try:
            data = json.loads(match.group(1))
        except json.JSONDecodeError:
            data = None
        if data is not None:

            def walk(obj) -> None:
                if isinstance(obj, dict):
                    for k, v in obj.items():
                        kl = str(k).lower()
                        if isinstance(v, str) and any(x in kl for x in ("icon", "logo")):
                            add(v)
                        else:
                            walk(v)
                elif isinstance(obj, list):
                    for item in obj:
                        walk(item)

            walk(data)
    for m in re.finditer(r'<img[^>]+src="([^"]+)"', html, re.I):
        src = m.group(1)
        if "/ma_icon/" in src.lower() or "icon" in src.lower():
            add(src)

    def rank(u: str) -> int:
        lu = u.lower()
        if "/ma_icon/" in lu:
            return 0
        if "/logo/" in lu:
            return 1
        if "icon" in lu:
            return 2
        return 9

    urls.sort(key=rank)
    return urls


def _yyb_detail_href_from_html(html: str) -> str | None:
    m = re.search(r'href="(/appdetail/[^"#?]+)"', html, re.I)
    return m.group(1) if m else None


def crawl_yyb_logo_one(product: str) -> Path | None:
    """应用宝搜索/详情页抓 App 图标，存到 assets/logos/{产品}_logo.png。"""
    print(f"  应用宝抓 Logo：{product}")
    fetch_html = None
    search_yyb_detail_href = None
    yyb_home = "https://sj.qq.com/"
    try:
        from spiders.yyb_backdrop import (  # type: ignore
            YYB_HOME,
            fetch_html as _fetch_html,
            search_yyb_detail_href as _search_href,
        )

        fetch_html = _fetch_html
        search_yyb_detail_href = _search_href
        yyb_home = YYB_HOME
    except Exception as exc:
        print(f"  警告：应用宝爬虫导入失败，改用直接请求：{exc}")

    def read_page(url: str) -> str:
        if fetch_html is not None:
            return fetch_html(url)
        return _fetch_text(url)

    href = None
    search_html = ""
    queries = [product]
    alt = re.sub(r"\s+", "", product)
    if alt != product:
        queries.append(alt)
    if search_yyb_detail_href is not None:
        for q in queries:
            href = search_yyb_detail_href(q)
            if href:
                break
    if not href:
        for q in queries:
            search_url = f"https://sj.qq.com/search?q={urllib.parse.quote(q)}"
            search_html = read_page(search_url)
            href = _yyb_detail_href_from_html(search_html)
            if href:
                break

    urls: list[str] = []
    if search_html:
        urls.extend(_extract_yyb_icon_urls(search_html))
    if href:
        detail_url = urllib.parse.urljoin(yyb_home, href)
        try:
            html = read_page(detail_url)
        except Exception as exc:
            print(f"  警告：应用宝详情失败：{exc}")
            html = ""
        if html:
            primary = _yyb_primary_icon_from_html(html)
            if primary:
                urls.insert(0, primary)
            urls.extend(_extract_yyb_icon_urls(html))
    uniq: list[str] = []
    seen: set[str] = set()
    for u in urls:
        if u not in seen:
            seen.add(u)
            uniq.append(u)
    urls = uniq
    if not urls:
        print(f"  警告：应用宝无 Logo：{product}")
        return None

    ensure_asset_dirs()
    dest = LOGO_DIR / f"{_safe_name(product)}_logo.png"
    for url in urls[:8]:
        data = _fetch(url)
        if not data:
            continue
        try:
            im = Image.open(io.BytesIO(data))
            im.load()
            if min(im.size) < 32:
                continue
            im = im.convert("RGBA")
            im.save(dest, "PNG")
        except Exception:
            continue
        print(f"  应用宝 Logo 已保存：{dest.name} {im.size[0]}x{im.size[1]}")
        return dest
    print(f"  警告：应用宝 Logo 下载失败：{product}")
    return None


def _larger_qhimg(src: str) -> str:
    """去掉 dm/72_72_100 这类缩放，改取原图。"""
    src = (src or "").strip()
    if src.startswith("//"):
        src = "https:" + src
    src = src.replace("http://", "https://")
    return re.sub(r"/dm/\d+_\d+_\d+/", "/", src)


def crawl_baoku_logo_one(product: str) -> Path | None:
    """用产品名表的软件号打开 360宝库详情页，保存 soft-icon。"""
    hit = find_lenovo_logo(product)
    if hit is not None:
        return hit
    from data_loader import load_product_meta

    xlsx = Path(__file__).resolve().parent / "产品名.xlsx"
    meta = load_product_meta(xlsx, product) or {}
    soft = re.sub(r"\D", "", str(meta.get("软件号") or ""))
    if not soft:
        print(f"  跳过360宝库：{product} 没有软件号")
        return None
    page = f"https://baoku.360.cn/soft/show/appid/{soft}"
    print(f"  360宝库抓 Logo：{product} appid={soft}")
    try:
        html = _fetch_text(page)
    except Exception as exc:
        print(f"  警告：360宝库页面失败：{exc}")
        return None
    if not html:
        print(f"  警告：360宝库页面为空：{product}")
        return None
    icon = ""
    for tag in re.findall(r"<img\b[^>]*>", html, flags=re.I):
        if not re.search(r'class=["\'][^"\']*\bsoft-icon\b', tag, flags=re.I):
            continue
        src = re.search(r'src=["\']([^"\']+)["\']', tag, flags=re.I)
        if src:
            icon = _larger_qhimg(src.group(1))
            break
    if not icon:
        print(f"  警告：360宝库无软件图标：{product}")
        return None
    data = _fetch(icon)
    if not data:
        print(f"  警告：360宝库图标下载失败：{product}")
        return None
    ensure_asset_dirs()
    dest = LOGO_DIR / f"{_safe_name(product)}_logo.png"
    try:
        im = Image.open(io.BytesIO(data))
        im.load()
        if min(im.size) < 32:
            print(f"  警告：360宝库图标过小：{product} {im.size}")
            return None
        im.convert("RGBA").save(dest, "PNG")
    except Exception as exc:
        print(f"  警告：360宝库图标无法保存：{exc}")
        return None
    print(f"  360宝库 Logo 已保存：{dest.name} {im.size[0]}x{im.size[1]}")
    return dest


def crawl_yyb_one(product: str, output_dir: Path) -> list[Path]:
    """腾讯应用宝截图。"""
    try:
        from spiders.yyb_backdrop import (  # type: ignore
            YYB_HOME,
            extract_capture_urls,
            fetch_html,
            save_capture_images,
            search_yyb_detail_href,
        )
    except Exception as exc:
        print(f"  警告：无法导入应用宝爬虫：{exc}")
        return []

    print(f"  应用宝搜索：{product}")
    href = search_yyb_detail_href(product)
    if not href:
        alt = re.sub(r"\s+", "", product)
        if alt != product:
            href = search_yyb_detail_href(alt)
    if not href:
        print(f"  ⚠️  应用宝未找到详情页：{product}")
        return []

    detail_url = urllib.parse.urljoin(YYB_HOME, href)
    print(f"  应用宝落地页: {detail_url}")
    try:
        html = fetch_html(detail_url)
    except Exception as exc:
        print(f"  ⚠️  应用宝详情失败：{exc}")
        return []
    urls = extract_capture_urls(html)
    if not urls:
        print(f"  ⚠️  应用宝无截图：{product}")
        return []
    print(f"  🖼️  应用宝 {len(urls)} 张")
    output_dir.mkdir(parents=True, exist_ok=True)
    saved = save_capture_images(product, urls, str(output_dir))
    return [Path(p) for p in saved if Path(p).exists()]


def crawl_msstore_one(product: str, output_dir: Path) -> list[Path]:
    """微软商店：搜索页抓取产品图 / 截图。"""
    query = urllib.parse.quote(product)
    search_url = (
        f"https://apps.microsoft.com/search?query={query}&hl=zh-cn&gl=CN"
    )
    print(f"  微软商店搜索：{product}")
    html = _fetch_text(search_url)
    if not html:
        # 备用 Suggest API
        api = (
            "https://apps.microsoft.com/api/products/search"
            f"?gl=CN&hl=zh-cn&query={query}&mediaType=apps"
        )
        raw = _fetch(api)
        if raw:
            try:
                data = json.loads(raw.decode("utf-8", "replace"))
            except json.JSONDecodeError:
                data = {}
            urls: list[str] = []
            for item in data.get("products") or data.get("Products") or []:
                for key in ("iconUrl", "IconUrl", "posterUrl", "PosterUrl", "image"):
                    u = item.get(key) if isinstance(item, dict) else None
                    if isinstance(u, str) and u.startswith("http"):
                        urls.append(u)
                imgs = item.get("screenshots") or item.get("Screenshots") or []
                for im in imgs:
                    if isinstance(im, str) and im.startswith("http"):
                        urls.append(im)
                    elif isinstance(im, dict):
                        u = im.get("url") or im.get("Url")
                        if isinstance(u, str) and u.startswith("http"):
                            urls.append(u)
                if urls:
                    break
            return _save_urls(product, urls[:5], output_dir)
        print(f"  ⚠️  微软商店页面获取失败：{product}")
        return []

    # 从搜索 HTML 抽图片
    urls = []
    for m in re.finditer(
        r'https://[^"\'\s>]*(?:store-images|images)[^"\'\s>]+\.(?:png|jpg|jpeg|webp)',
        html,
        re.I,
    ):
        u = m.group(0).rstrip("\\")
        if u not in urls:
            urls.append(u)
    # 详情链接再抓
    detail = None
    for m in re.finditer(r'href="(/detail/[^"]+)"', html):
        detail = "https://apps.microsoft.com" + m.group(1)
        break
    if detail and len(urls) < 2:
        dhtml = _fetch_text(detail)
        for m in re.finditer(
            r'https://[^"\'\s>]*(?:store-images|images)[^"\'\s>]+\.(?:png|jpg|jpeg|webp)',
            dhtml,
            re.I,
        ):
            u = m.group(0).rstrip("\\")
            if u not in urls:
                urls.append(u)

    if not urls:
        print(f"  ⚠️  微软商店未找到图片：{product}")
        return []
    print(f"  🖼️  微软商店候选 {len(urls)} 张")
    return _save_urls(product, urls[:5], output_dir)


def _save_urls(product: str, urls: list[str], output_dir: Path) -> list[Path]:
    output_dir.mkdir(parents=True, exist_ok=True)
    base = _safe_name(product)
    saved: list[Path] = []
    for idx, url in enumerate(urls):
        data = _fetch(url)
        if not data:
            continue
        name = f"{base}软件图.png" if idx == 0 else f"{base}软件图_{idx + 1}.png"
        path = output_dir / name
        try:
            im = Image.open(io.BytesIO(data))
            im.load()
            if im.mode not in ("RGB", "RGBA"):
                im = im.convert("RGBA")
            im.save(path, "PNG")
            saved.append(path)
            print(f"  ✅ {name}")
        except Exception:
            path.write_bytes(data)
            if path.exists():
                saved.append(path)
    return saved


def _load_font(size: int) -> ImageFont.ImageFont:
    candidates = [
        r"C:\Windows\Fonts\msyhbd.ttc",
        r"C:\Windows\Fonts\msyh.ttc",
        r"C:\Windows\Fonts\simhei.ttf",
        r"C:\Windows\Fonts\simsun.ttc",
    ]
    for path in candidates:
        try:
            return ImageFont.truetype(path, size=size)
        except OSError:
            continue
    return ImageFont.load_default()


def _promo_lines(product: str) -> list[str]:
    """高冲击力短文案（适配半屏）。"""
    name = re.sub(r"\s+", "", product)[:10] or "软件"
    pool = [
        [f"{name}", "官方正版 一键下载"],
        [f"立即安装{name}", "畅享极速体验"],
        [f"{name}电脑版", "安全稳定 免费下载"],
        ["3分钟搞定安装", f"{name}即装即用"],
        ["海量用户首选", f"{name}官方入口"],
    ]
    # 按产品名长度选不超宽的
    for lines in pool:
        if sum(len(x) for x in lines) <= 22:
            return lines
    return [name, "官方下载 即刻安装"]


def _fit_text_lines(
    draw: ImageDraw.ImageDraw,
    text: str,
    max_width: int,
    max_size: int,
    min_size: int,
) -> tuple[list[str], ImageFont.ImageFont]:
    """先单行缩小，仍超宽再对半拆成两行。"""
    text = re.sub(r"\s+", "", text) or "软件"
    for size in range(max_size, min_size - 1, -4):
        font = _load_font(size)
        bbox = draw.textbbox((0, 0), text, font=font)
        if bbox[2] - bbox[0] <= max_width:
            return [text], font
    mid = max(1, len(text) // 2)
    lines = [text[:mid], text[mid:]]
    for size in range(max_size, min_size - 1, -4):
        font = _load_font(size)
        widths = [draw.textbbox((0, 0), line, font=font)[2] for line in lines]
        if max(widths) <= max_width:
            return lines, font
    return lines, _load_font(min_size)


def generate_name_download_image(
    product: str,
    output_dir: Path,
    size: tuple[int, int] = (1280, 720),
) -> Path | None:
    """没有 Logo 时的兜底：上半产品名，下半「立即下载」。"""
    output_dir.mkdir(parents=True, exist_ok=True)
    w, h = size
    band_h = int(h * 0.34)
    img = Image.new("RGB", (w, h), (14, 48, 78))
    draw = ImageDraw.Draw(img)
    top_h = h - band_h
    for y in range(top_h):
        t = y / max(top_h - 1, 1)
        draw.line(
            [(0, y), (w, y)],
            fill=(
                int(14 + 10 * t),
                int(48 + 42 * t),
                int(78 + 28 * t),
            ),
        )
    draw.rectangle((0, top_h, w, h), fill=(242, 181, 68))

    name = re.sub(r"\s+", "", product) or "软件"
    lines, font = _fit_text_lines(draw, name, w - 120, 108, 52)
    line_gap = 16
    heights = []
    for line in lines:
        bbox = draw.textbbox((0, 0), line, font=font)
        heights.append(bbox[3] - bbox[1])
    block_h = sum(heights) + line_gap * (len(lines) - 1)
    y = max(36, (top_h - block_h) // 2)
    for line, lh in zip(lines, heights):
        bbox = draw.textbbox((0, 0), line, font=font)
        x = (w - (bbox[2] - bbox[0])) // 2
        draw.text((x, y), line, fill=(255, 255, 255), font=font)
        y += lh + line_gap

    cta = "立即下载"
    cta_font = _load_font(92)
    bbox = draw.textbbox((0, 0), cta, font=cta_font)
    tw, th = bbox[2] - bbox[0], bbox[3] - bbox[1]
    draw.text(
        ((w - tw) // 2, top_h + (band_h - th) // 2 - 8),
        cta,
        fill=(28, 36, 48),
        font=cta_font,
    )

    out = output_dir / f"{_safe_name(product)}下载图.png"
    img.save(out, "PNG", optimize=True)
    print(f"  ✅ 已生成名称下载图：{out.name}")
    return out if out.exists() else None


def generate_promo_image(
    product: str,
    output_dir: Path,
    logo_path: Path | None = None,
    size: tuple[int, int] = (1280, 720),
) -> Path | None:
    """
    上半贴真实 Logo，下半产品名和一句下载文案。
    没有 Logo 文件时不生成，避免用产品名前几个字画圆标。
    默认 1280x720，输出 PNG，再由主流程压到 ≤400KB。
    """
    logo_file = Path(logo_path) if logo_path else None
    if logo_file is None or not logo_file.exists() or logo_file.stat().st_size <= 0:
        print(f"  跳过推广图：{product} 没有真实 Logo")
        return None
    output_dir.mkdir(parents=True, exist_ok=True)
    w, h = size
    img = Image.new("RGB", (w, h), (12, 28, 68))
    draw = ImageDraw.Draw(img)

    # 上半背景渐变
    for y in range(h // 2):
        t = y / max(h // 2 - 1, 1)
        r = int(18 + 40 * t)
        g = int(60 + 50 * t)
        b = int(140 + 40 * t)
        draw.line([(0, y), (w, y)], fill=(r, g, b))
    # 下半深色冲击区
    for y in range(h // 2, h):
        t = (y - h // 2) / max(h // 2 - 1, 1)
        r = int(220 - 40 * t)
        g = int(60 - 20 * t)
        b = int(40 - 10 * t)
        draw.line([(0, y), (w, y)], fill=(r, g, b))

    try:
        logo = Image.open(logo_file).convert("RGBA")
    except Exception as exc:
        print(f"  跳过推广图：Logo 无法打开 {logo_file.name}：{exc}")
        return None
    logo.thumbnail((340, 340), Image.Resampling.LANCZOS)
    lx = w // 2 - logo.width // 2
    ly = h // 4 - logo.height // 2
    plate = Image.new("RGBA", (logo.width + 40, logo.height + 40), (255, 255, 255, 230))
    img.paste(plate, (lx - 20, ly - 20), plate)
    img.paste(logo, (lx, ly), logo)

    # 下半文案
    lines = _promo_lines(product)
    f_big = _load_font(78)
    f_sub = _load_font(48)
    y0 = h // 2 + 80
    for i, line in enumerate(lines):
        font = f_big if i == 0 else f_sub
        bbox = draw.textbbox((0, 0), line, font=font)
        tw = bbox[2] - bbox[0]
        x = (w - tw) // 2
        # 描边增强冲击力
        for dx, dy in ((-2, 0), (2, 0), (0, -2), (0, 2)):
            draw.text((x + dx, y0 + dy), line, fill=(0, 0, 0), font=font)
        draw.text((x, y0), line, fill=(255, 255, 255), font=font)
        y0 += 100 if i == 0 else 70

    out = output_dir / f"{_safe_name(product)}推广图.png"
    img.save(out, "PNG", optimize=True)
    print(f"  ✅ 已生成推广图：{out.name}")
    return out if out.exists() else None
