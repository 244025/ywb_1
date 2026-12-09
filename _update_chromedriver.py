# -*- coding: utf-8 -*-
"""把项目 chromedriver.exe 换成和本机 Chrome 同主版本。国内镜像优先。"""
import io
import os
import re
import subprocess
import sys
import zipfile
import urllib.request
from pathlib import Path

ROOT = Path(__file__).resolve().parent
DEST = ROOT / "chromedriver.exe"
MIRRORS = (
    "https://cdn.npmmirror.com/binaries/chrome-for-testing/{v}/win64/chromedriver-win64.zip",
    "https://registry.npmmirror.com/-/binary/chrome-for-testing/{v}/win64/chromedriver-win64.zip",
)


def chrome_version() -> str:
    for p in (
        Path(os.environ.get("PROGRAMFILES", r"C:\Program Files")) / "Google/Chrome/Application/chrome.exe",
        Path(os.environ.get("PROGRAMFILES(X86)", r"C:\Program Files (x86)")) / "Google/Chrome/Application/chrome.exe",
        Path(os.environ.get("LOCALAPPDATA", "")) / "Google/Chrome/Application/chrome.exe",
    ):
        if p.exists():
            out = subprocess.check_output(
                ["powershell", "-NoProfile", "-Command",
                 f"(Get-Item '{p}').VersionInfo.ProductVersion"],
                text=True,
            ).strip()
            if out:
                return out
    return ""


def fetch(url: str) -> bytes:
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
    with urllib.request.urlopen(req, timeout=45) as resp:
        return resp.read()


def main() -> int:
    ver = chrome_version() or "152.0.7977.65"
    print("Chrome", ver)
    versions = [ver]
    m = re.match(r"^(\d+\.\d+\.\d+)\.(\d+)$", ver)
    if m:
        patch = int(m.group(2))
        if patch > 0:
            versions.append(f"{m.group(1)}.{patch - 1}")
    data = b""
    used = ""
    for v in versions:
        for tmpl in MIRRORS:
            url = tmpl.format(v=v)
            print("GET", url, flush=True)
            try:
                data = fetch(url)
                used = url
                print("ok", len(data), "bytes")
                break
            except Exception as exc:
                print("fail", exc)
        if data:
            break
    if not data:
        print("下载失败，请检查网络", file=sys.stderr)
        return 1
    zf = zipfile.ZipFile(io.BytesIO(data))
    names = [n for n in zf.namelist() if n.lower().endswith("chromedriver.exe")]
    payload = zf.read(names[0])
    bak = DEST.with_suffix(".exe.bak")
    if DEST.exists():
        try:
            if bak.exists():
                bak.unlink()
            DEST.replace(bak)
        except OSError:
            pass
    tmp = DEST.with_suffix(".exe.new")
    tmp.write_bytes(payload)
    try:
        os.replace(tmp, DEST)
    except OSError as exc:
        print("chromedriver.exe 被占用，已放到", tmp, exc)
        return 2
    print("已安装", DEST)
    print("来源", used)
    os.system(f'"{DEST}" --version')
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
