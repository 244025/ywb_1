# -*- coding: utf-8 -*-
"""把现有 Excel / CSV 导入 MySQL。可重复执行，每次整表替换。

默认读上一级目录里的四份源文件。连接用本目录或上一级的 mysql.json。
"""

from __future__ import annotations

import argparse
import csv
import sys
from pathlib import Path

from catalog_db import replace_all, rows_from_xlsx_records
from data_loader import read_xlsx_rows, rows_to_dicts

ROOT = Path(__file__).resolve().parent
OLD_ROOT = ROOT.parent


def _load_pids(path: Path) -> list[dict]:
    items: list[dict] = []
    with path.open(encoding="utf-8-sig", newline="") as handle:
        for row in csv.DictReader(handle):
            pid = str(row.get("pid") or row.get("PID") or row.get("新PID") or "").strip()
            if not pid:
                continue
            status = str(row.get("状态") or row.get("status") or "").strip()
            items.append({"pid": pid, "status": status})
    return items


def import_sources(
    product_xlsx: Path,
    detail_xlsx: Path,
    config_xlsx: Path,
    pid_csv: Path,
) -> dict[str, int]:
    products = rows_from_xlsx_records(
        "products", rows_to_dicts(read_xlsx_rows(product_xlsx))
    )
    details = rows_from_xlsx_records(
        "details", rows_to_dicts(read_xlsx_rows(detail_xlsx))
    )
    configs = rows_from_xlsx_records(
        "configs", rows_to_dicts(read_xlsx_rows(config_xlsx))
    )
    pids = _load_pids(pid_csv)
    return replace_all(products, details, configs, pids)


def main() -> int:
    parser = argparse.ArgumentParser(description="把产品名 / 产品详情 / config / PID 导入 SQLite")
    parser.add_argument("--from-dir", type=Path, default=OLD_ROOT, help="源文件所在目录")
    args = parser.parse_args()
    src = args.from_dir
    counts = import_sources(
        src / "产品名.xlsx",
        src / "产品详情.xlsx",
        src / "config.xlsx",
        src / "PID管理.csv",
    )
    print(
        "已导入 "
        f"产品 {counts['products']}，"
        f"详情 {counts['product_details']}，"
        f"config {counts['configs']}，"
        f"PID {counts['pid_pool']}"
    )
    return 0


if __name__ == "__main__":
    sys.exit(main())
