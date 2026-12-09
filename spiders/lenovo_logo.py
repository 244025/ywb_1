"""
从联想应用商店 (https://lestore.lenovo.com/) 爬取产品 Logo 到 assets/logos。
"""
from __future__ import annotations

import base64
import csv
import io
import json
import os
import re
import time
import urllib.parse
import urllib.request
from dataclasses import dataclass
from pathlib import Path

from cryptography.hazmat.primitives import padding
from cryptography.hazmat.primitives.ciphers import Cipher, algorithms, modes
from PIL import Image, ImageDraw, ImageFont

from asset_paths import LOGO_DIR, ROOT, ensure_asset_dirs

SCRIPT_DIR = str(ROOT)


def ensure_project_dirs() -> None:
    ensure_asset_dirs()


LESTORE_HOME = "https://lestore.lenovo.com/"
LESTORE_SEARCH = "https://lestore.lenovo.com/search?k={query}"
LESTORE_SEARCH_API = "/api/webstorecontents/search/contents"
LESTORE_DETAIL_API = "/api/webstorecontents/app/details"
LESTORE_AES_KEY = b"65023EC4BA7420BB"

DEFAULT_CSV = str(ROOT / "产品名.csv")
DEFAULT_FAIL_CSV = str(ROOT / "logs" / "爬取失败_联想.csv")
IMAGE3_FOLDER = str(LOGO_DIR)
COPIES_PER_PRODUCT = 5
CANVAS_SIZE = (510, 340)
CANVAS_BG = (255, 255, 255, 255)
TEXT_COLOR = (24, 25, 28, 255)
TEXT_AREA_H = 72
TEXT_START_SIZE = 36
TEXT_MIN_SIZE = 16
REQUEST_TIMEOUT = 20
MIN_IMAGE_SIZE = 48
USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/122.0.0.0 Safari/537.36"
)

_block_card_re = re.compile(
    r'<a\s+class="BlockCard"[^>]*href="(?P<href>[^"]+/detail/[^"?#]+)"[^>]*>(?P<body>.*?)</a>',
    re.I | re.S,
)
_block_logo_re = re.compile(r"""<img\s+class="logo"\s+src="([^"]+)""", re.I)
_block_title_re = re.compile(r"""<div\s+class="title"[^>]*title="([^"]*)""", re.I)


@dataclass
class LogoDownload:
    """下载的 Logo：静态单帧或 GIF 多帧。"""
    frames: list[Image.Image]
    durations: list[int]
    is_animated: bool


def safe_filename(name: str) -> str:
    name = name.strip()
    for ch in '<>:"/\\|?*':
        name = name.replace(ch, "_")
    name = re.sub(r"\s+", "_", name)
    return name[:80] or "product"


def read_product_names(csv_path: str) -> list[str]:
    if not os.path.isfile(csv_path):
        raise FileNotFoundError(f"找不到 CSV 文件：{csv_path}")

    with open(csv_path, "r", encoding="utf-8-sig", newline="") as f:
        rows = [r for r in csv.reader(f) if r and any(cell.strip() for cell in r)]

    if not rows:
        return []

    header = [c.strip() for c in rows[0]]
    header_keys = {"产品名", "产品", "名称", "name", "product"}
    col = 0
    data_rows = rows[1:]

    if header[0] in header_keys or (len(header) > 1 and any(h in header_keys for h in header)):
        for i, h in enumerate(header):
            if h in header_keys:
                col = i
                break
    else:
        data_rows = rows

    names: list[str] = []
    for row in data_rows:
        if col >= len(row):
            continue
        val = row[col].strip()
        if val and val not in names:
            names.append(val)
    return names


def normalize_url(url: str) -> str:
    url = url.strip()
    if url.startswith("//"):
        return "https:" + url
    return url


def _lestore_encrypt_payload(payload: dict) -> bytes:
    plain = json.dumps(payload, ensure_ascii=False, separators=(",", ":"))
    padder = padding.PKCS7(128).padder()
    data = padder.update(plain.encode("utf-8")) + padder.finalize()
    cipher = Cipher(algorithms.AES(LESTORE_AES_KEY), modes.CBC(LESTORE_AES_KEY))
    encryptor = cipher.encryptor()
    encrypted = base64.b64encode(encryptor.update(data) + encryptor.finalize()).decode("ascii")
    return json.dumps({"data": encrypted}, ensure_ascii=False).encode("utf-8")


def post_lestore_api(path: str, payload: dict, referer: str | None = None) -> dict:
    url = LESTORE_HOME.rstrip("/") + path
    req = urllib.request.Request(
        url,
        data=_lestore_encrypt_payload(payload),
        headers={
            "User-Agent": USER_AGENT,
            "Accept": "application/json, text/plain, */*",
            "Content-Type": "application/json;charset=UTF-8",
            "Origin": LESTORE_HOME.rstrip("/"),
            "Referer": referer or LESTORE_HOME,
        },
        method="POST",
    )
    with urllib.request.urlopen(req, timeout=REQUEST_TIMEOUT) as resp:
        return json.loads(resp.read().decode("utf-8"))


def _name_score(product: str, candidate: str) -> int:
    p = product.strip().lower()
    c = candidate.strip().lower()
    if not p or not c:
        return 0
    if p == c:
        return 100
    if c.startswith(p):
        return 90
    if p in c:
        return 80
    if c.startswith(p[: max(2, len(p) // 2)]):
        return 50
    # 错字容忍：首字相同、长度接近、仅差一字（如 海欧 / 海鸥）
    if len(p) >= 2 and len(c) >= 2 and p[0] == c[0] and abs(len(p) - len(c)) <= 1:
        same = sum(1 for a, b in zip(p, c) if a == b)
        if same >= max(1, min(len(p), len(c)) - 1):
            return 55
    return 0


def _extract_soft_id(href: str) -> str:
    match = re.search(r"/detail/([^/?#\"']+)", href)
    return match.group(1) if match else ""


def resolve_app_logo(app: dict, referer: str) -> str | None:
    soft_id = str(app.get("softID") or app.get("softId") or _extract_soft_id(str(app.get("href") or "")))
    detail_ref = referer or (f"{LESTORE_HOME.rstrip('/')}/detail/{soft_id}" if soft_id else LESTORE_HOME)
    logo = normalize_url(str(app.get("logoFile") or ""))
    if logo.startswith("http"):
        return logo
    if soft_id:
        return fetch_detail_logo_url(soft_id, detail_ref)
    return None


def fetch_html(url: str) -> str:
    req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT})
    with urllib.request.urlopen(req, timeout=REQUEST_TIMEOUT) as resp:
        return resp.read().decode("utf-8", "replace")


def parse_block_cards(html: str) -> list[dict]:
    """解析 search?k= 页面 BlockCard（与前端搜索结果卡片结构一致）。"""
    cards: list[dict] = []
    for match in _block_card_re.finditer(html):
        body = match.group("body")
        logo_m = _block_logo_re.search(body)
        if not logo_m:
            continue
        title_m = _block_title_re.search(body)
        href = match.group("href")
        soft_id = _extract_soft_id(href)
        cards.append({
            "softName": title_m.group(1).strip() if title_m else "",
            "softID": soft_id,
            "href": href,
            "logoFile": normalize_url(logo_m.group(1)),
        })
    return cards


def pick_best_lenovo_app(product_name: str, apps: list[dict], min_score: int = 50) -> dict | None:
    best_app = None
    best_score = 0
    for app in apps:
        name = str(app.get("softName") or "").strip()
        if not name:
            continue
        score = _name_score(product_name, name)
        if score > best_score:
            best_score = score
            best_app = app
    if best_score >= min_score:
        return best_app
    return None


def pick_best_lenovo_logo(product_name: str, apps: list[dict], referer: str = "") -> str | None:
    app = pick_best_lenovo_app(product_name, apps, min_score=50)
    if not app:
        return None
    return resolve_app_logo(app, referer)


def fetch_detail_logo_url(soft_id: str, referer: str) -> str | None:
    if not soft_id:
        return None
    try:
        obj = post_lestore_api(
            LESTORE_DETAIL_API,
            {"softId": str(soft_id)},
            referer=referer,
        )
    except Exception:
        return None
    if obj.get("status") != 0:
        return None
    data = obj.get("data") or {}
    url = normalize_url(str(data.get("logoFile") or ""))
    if url.startswith("http"):
        return url
    return None


def search_lenovo_cards(product_name: str) -> tuple[list[dict], str]:
    """通过 https://lestore.lenovo.com/search?k={产品名} 搜索，返回卡片列表与 search_url。"""
    query = product_name.strip()
    search_url = LESTORE_SEARCH.format(query=urllib.parse.quote(query))
    print(f"  访问搜索页: {search_url}")

    cards: list[dict] = []
    try:
        html = fetch_html(search_url)
        cards = parse_block_cards(html)
        if cards:
            print(f"  搜索页 BlockCard：{len(cards)} 条")
    except Exception as exc:
        print(f"  ⚠️  搜索页访问失败：{exc}")

    if not cards:
        # 联想搜索页为 SPA，urllib 拿不到渲染后的 BlockCard，走页面同款搜索接口
        try:
            obj = post_lestore_api(
                LESTORE_SEARCH_API,
                {"searchKey": query},
                referer=search_url,
            )
            if obj.get("status") == 0:
                cards = (obj.get("data") or {}).get("apps") or []
                if cards:
                    print(f"  搜索接口补全：{len(cards)} 条")
        except Exception as exc:
            print(f"  ⚠️  搜索接口失败：{exc}")

    return cards, search_url


def search_lenovo_detail_href(product_name: str) -> str | None:
    """通过 search?k= 搜索并返回详情页路径，如 /detail/L119667。"""
    query = product_name.strip()
    cards, _search_url = search_lenovo_cards(query)
    if not cards:
        return None

    app = pick_best_lenovo_app(query, cards, min_score=50)
    if not app:
        app = pick_best_lenovo_app(query, cards, min_score=30)
        if app:
            print(f"  ↩️  宽松匹配：{app.get('softName')}")
    if not app:
        return None

    soft_id = str(
        app.get("softID") or app.get("softId") or _extract_soft_id(str(app.get("href") or ""))
    ).strip()
    if not soft_id:
        return None

    soft_name = str(app.get("softName") or "")
    print(f"  匹配：{soft_name} → /detail/{soft_id}")
    return f"/detail/{soft_id}"


def search_lenovo_icon(product_name: str) -> str | None:
    """通过 https://lestore.lenovo.com/search?k={产品名} 搜索并取 Logo。"""
    query = product_name.strip()
    cards, search_url = search_lenovo_cards(query)
    if not cards:
        return None

    icon = pick_best_lenovo_logo(query, cards, search_url)
    if icon:
        return icon

    loose_app = pick_best_lenovo_app(query, cards, min_score=30)
    if loose_app:
        icon = resolve_app_logo(loose_app, search_url)
        if icon:
            print(f"  ↩️  宽松匹配：{loose_app.get('softName')}")
            return icon

    return None


def download_logo(url: str) -> LogoDownload | None:
    """下载 Logo；GIF 保留全部动画帧及每帧时长。"""
    url = normalize_url(url)
    try:
        req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT})
        with urllib.request.urlopen(req, timeout=REQUEST_TIMEOUT) as resp:
            data = resp.read()
        if len(data) > 8 * 1024 * 1024:
            return None

        im = Image.open(io.BytesIO(data))
        frame_count = getattr(im, "n_frames", 1)
        is_gif = (im.format or "").upper() == "GIF"

        if is_gif and frame_count > 1:
            frames: list[Image.Image] = []
            durations: list[int] = []
            for i in range(frame_count):
                im.seek(i)
                frame = im.convert("RGBA")
                if frame.width < MIN_IMAGE_SIZE or frame.height < MIN_IMAGE_SIZE:
                    return None
                frames.append(frame)
                durations.append(max(50, int(im.info.get("duration", 100) or 100)))
            print(f"  🎞️  GIF Logo：{frame_count} 帧")
            return LogoDownload(frames=frames, durations=durations, is_animated=True)

        im.seek(0)
        im.load()
        if im.width < MIN_IMAGE_SIZE or im.height < MIN_IMAGE_SIZE:
            return None
        return LogoDownload(
            frames=[im.convert("RGBA")],
            durations=[100],
            is_animated=False,
        )
    except Exception:
        return None


def _load_font(size: int, bold: bool = True) -> ImageFont.FreeTypeFont | ImageFont.ImageFont:
    if bold:
        paths = (
            "C:/Windows/Fonts/msyhbd.ttc",
            "C:/Windows/Fonts/simhei.ttf",
            "C:/Windows/Fonts/msyh.ttc",
            "/System/Library/Fonts/PingFang.ttc",
            "/usr/share/fonts/truetype/noto/NotoSansCJK-Bold.ttc",
            "/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc",
        )
    else:
        paths = (
            "C:/Windows/Fonts/msyh.ttc",
            "/System/Library/Fonts/PingFang.ttc",
            "/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc",
        )
    for path in paths:
        if os.path.isfile(path):
            try:
                return ImageFont.truetype(path, size)
            except OSError:
                continue
    return ImageFont.load_default()


def _fit_font(draw: ImageDraw.ImageDraw, text: str, max_width: int, start_size: int = TEXT_START_SIZE):
    for size in range(start_size, TEXT_MIN_SIZE - 1, -1):
        font = _load_font(size, bold=True)
        bbox = draw.textbbox((0, 0), text, font=font)
        if bbox[2] - bbox[0] <= max_width:
            return font, bbox
    font = _load_font(TEXT_MIN_SIZE, bold=True)
    return font, draw.textbbox((0, 0), text, font=font)


def _fit_logo_size(icon: Image.Image, max_w: int, max_h: int) -> Image.Image:
    w, h = icon.size
    if w <= 0 or h <= 0:
        return icon
    scale = min(max_w / w, max_h / h)
    if abs(scale - 1.0) < 1e-6:
        return icon
    new_w = max(1, round(w * scale))
    new_h = max(1, round(h * scale))
    return icon.resize((new_w, new_h), Image.Resampling.LANCZOS)


def compose_logo_card(product_name: str, logo: Image.Image) -> Image.Image:
    cw, ch = CANVAS_SIZE
    canvas = Image.new("RGBA", CANVAS_SIZE, CANVAS_BG)

    text_area_h = TEXT_AREA_H
    top_pad = 24
    logo_max_h = ch - text_area_h - top_pad - 16
    logo_max_w = int(cw * 0.62)

    icon = logo.copy()
    if icon.mode != "RGBA":
        icon = icon.convert("RGBA")
    icon = _fit_logo_size(icon, logo_max_w, logo_max_h)

    lx = (cw - icon.width) // 2
    ly = top_pad + (logo_max_h - icon.height) // 2
    canvas.paste(icon, (lx, ly), icon)

    draw = ImageDraw.Draw(canvas)
    label = product_name.strip()
    font, bbox = _fit_font(draw, label, max_width=int(cw * 0.88))
    tw = bbox[2] - bbox[0]
    tx = (cw - tw) // 2 - bbox[0]
    ty = ch - text_area_h + (text_area_h - (bbox[3] - bbox[1])) // 2 - bbox[1]
    draw.text((tx, ty), label, fill=TEXT_COLOR, font=font)

    return canvas


def _save_card_gif(cards: list[Image.Image], durations: list[int], path: str) -> None:
    rgb_frames = [card.convert("RGB") for card in cards]
    rgb_frames[0].save(
        path,
        save_all=True,
        append_images=rgb_frames[1:],
        duration=durations,
        loop=0,
        format="GIF",
        disposal=2,
    )


def fetch_product_logo(product_name: str) -> tuple[LogoDownload | None, str | None]:
    icon_url = search_lenovo_icon(product_name)
    if not icon_url:
        print(f"  ⚠️  联想商店未找到：{product_name}")
        return None, "联想商店未找到"

    print(f"  下载图标: {icon_url}")
    logo = download_logo(icon_url)
    if logo is None:
        print(f"  ❌ 图标下载失败：{product_name}")
        return None, "图标下载失败"
    return logo, None


def write_failures_csv(failures: list[tuple[str, str]], csv_path: str) -> None:
    with open(csv_path, "w", encoding="utf-8-sig", newline="") as f:
        writer = csv.writer(f)
        writer.writerow(["产品名", "失败原因"])
        for name, reason in failures:
            writer.writerow([name, reason])


def _cleanup_product_files(base: str, folder: str) -> None:
    for old in os.listdir(folder):
        if old == f"{base}.png" or old.startswith(f"{base}_") or old == f"{base}.gif":
            try:
                os.remove(os.path.join(folder, old))
            except OSError:
                pass


def save_product_copies(product_name: str, logo: LogoDownload, image3_folder: str) -> list[str]:
    os.makedirs(image3_folder, exist_ok=True)
    base = safe_filename(product_name)
    saved: list[str] = []

    _cleanup_product_files(base, image3_folder)

    if logo.is_animated:
        cards = [compose_logo_card(product_name, frame) for frame in logo.frames]
        base_time = time.time()
        for i in range(COPIES_PER_PRODUCT):
            filename = f"{base}.gif" if i == 0 else f"{base}_{i + 1}.gif"
            path = os.path.join(image3_folder, filename)
            _save_card_gif(cards, logo.durations, path)
            ts = base_time + i
            os.utime(path, (ts, ts))
            saved.append(path)
        print(f"  🎞️  已保存 {len(saved)} 个 GIF 卡片（各 {len(cards)} 帧）")
        return saved

    card = compose_logo_card(product_name, logo.frames[0])
    base_time = time.time()
    for i in range(COPIES_PER_PRODUCT):
        filename = f"{base}.png" if i == 0 else f"{base}_{i + 1}.png"
        path = os.path.join(image3_folder, filename)
        card.save(path, "PNG")
        ts = base_time + i
        os.utime(path, (ts, ts))
        saved.append(path)

    return saved


def crawl_products(
    csv_path: str = DEFAULT_CSV,
    image3_folder: str = IMAGE3_FOLDER,
    fail_csv_path: str = DEFAULT_FAIL_CSV,
) -> dict[str, list[str]]:
    """从 产品名.csv 爬取 Logo 到 assets/logos。失败项写入 fail_csv_path。"""
    ensure_project_dirs()
    products = read_product_names(csv_path)
    if not products:
        print(f"❌ CSV 中没有有效产品名：{csv_path}")
        return {}

    print(f"📋 共 {len(products)} 个产品 → 联想应用商店")
    os.makedirs(image3_folder, exist_ok=True)

    result: dict[str, list[str]] = {}
    failures: list[tuple[str, str]] = []
    for idx, name in enumerate(products, start=1):
        print(f"\n[{idx}/{len(products)}] {name}")
        logo, reason = fetch_product_logo(name)
        if logo is None:
            failures.append((name, reason or "未知错误"))
            continue
        paths = save_product_copies(name, logo, image3_folder)
        result[name] = paths
        print(f"  ✅ 已保存 {len(paths)} 张 → {image3_folder}")
        time.sleep(0.8)

    if failures:
        write_failures_csv(failures, fail_csv_path)
        print(f"📝 失败 {len(failures)} 个，已写入：{os.path.abspath(fail_csv_path)}")
    elif os.path.isfile(fail_csv_path):
        try:
            os.remove(fail_csv_path)
        except OSError:
            pass

    print(f"\n🕷️  爬取完成：成功 {len(result)}/{len(products)} 个产品")
    return result


if __name__ == "__main__":
    crawl_products()
