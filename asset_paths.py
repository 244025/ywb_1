# -*- coding: utf-8 -*-
"""本项目素材目录：Logo 与上传图都放在 assets/ 下，不再读写其它项目文件夹。"""

from __future__ import annotations

import shutil
from pathlib import Path

ROOT = Path(__file__).resolve().parent
ASSETS_DIR = ROOT / "assets"
LOGO_DIR = ASSETS_DIR / "logos"
IMAGE_DIR = ASSETS_DIR / "images"

# 仅作只读回退：本项目还没有该文件时，从旧项目拷一份进来
LEGACY_APNG_ROOT = Path(r"d:\Desktop\apng生成")
LEGACY_LOGO_DIR = LEGACY_APNG_ROOT / "image3"
LEGACY_IMAGE_DIR = LEGACY_APNG_ROOT / "lenovo_spider_Backdrop" / "out_backdrop_img"


def ensure_asset_dirs() -> None:
    LOGO_DIR.mkdir(parents=True, exist_ok=True)
    IMAGE_DIR.mkdir(parents=True, exist_ok=True)


def adopt_file(src: Path, dest_dir: Path) -> Path:
    """把旧目录里的文件拷到本项目对应目录，后续只读本地。"""
    dest_dir.mkdir(parents=True, exist_ok=True)
    dest = dest_dir / src.name
    if src.resolve() == dest.resolve():
        return dest
    if not dest.exists() or dest.stat().st_size == 0:
        shutil.copy2(src, dest)
    return dest
