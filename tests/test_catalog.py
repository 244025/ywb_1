# -*- coding: utf-8 -*-
"""对照旧 Excel 实现，确认 MySQL 读出来的结果一致，并检查 PID 索引。"""

from __future__ import annotations

import importlib.util
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
OLD_ROOT = ROOT.parent
sys.path.insert(0, str(ROOT))

import data_loader as new_loader  # noqa: E402
from catalog_db import connect  # noqa: E402


def _old_loader():
    spec = importlib.util.spec_from_file_location(
        "old_data_loader", OLD_ROOT / "data_loader.py"
    )
    module = importlib.util.module_from_spec(spec)
    sys.modules["old_data_loader"] = module
    spec.loader.exec_module(module)
    return module


def _eq(label: str, got, expected) -> None:
    if got != expected:
        raise SystemExit(f"{label} 不一致\n新: {got!r}\n旧: {expected!r}")
    print(f"ok {label}")


def main() -> int:
    old = _old_loader()
    product_xlsx = OLD_ROOT / "产品名.xlsx"
    config_xlsx = OLD_ROOT / "config.xlsx"
    detail_xlsx = OLD_ROOT / "产品详情.xlsx"
    pid_csv = OLD_ROOT / "PID管理.csv"

    old_counts = old.load_upload_counts(product_xlsx)
    old_first_round = [
        name
        for name in old.load_product_list(product_xlsx, status_filter="待上线")
        if old_counts.get(name, 0) == 0
    ]
    _eq(
        "首轮（启用且上线次数=0）",
        new_loader.load_product_list(
            product_xlsx, status_filter="启用", max_upload_count=0
        ),
        old_first_round,
    )
    old_active = old.load_product_list(
        product_xlsx, exclude_statuses=("禁用",), min_upload_count=1
    )
    _eq(
        "下一轮（启用且上线次数>=1）",
        new_loader.load_product_list(
            product_xlsx,
            status_filter="启用",
            min_upload_count=1,
        ),
        old_active,
    )
    _eq(
        "1v1未上",
        new_loader.load_product_list(
            product_xlsx, status_filter="未上", status_column="1v1图文"
        ),
        old.load_product_list(
            product_xlsx, status_filter="未上", status_column="1v1图文"
        ),
    )
    _eq(
        "全部产品",
        new_loader.load_product_list(product_xlsx),
        old.load_product_list(product_xlsx),
    )
    _eq(
        "上线次数",
        new_loader.load_upload_counts(product_xlsx),
        old.load_upload_counts(product_xlsx),
    )
    _eq(
        "未用PID",
        new_loader.count_unused_pids(pid_csv),
        old.count_unused_pids(pid_csv),
    )

    new_cfg = new_loader.load_config(config_xlsx)
    old_cfg = old.load_config(config_xlsx)
    _eq("config条数", len(new_cfg), len(old_cfg))
    old_by_name = {row["产品名"]: row for row in old_cfg}
    for row in new_cfg:
        name = row["产品名"]
        if name not in old_by_name:
            raise SystemExit(f"config 多出产品 {name}")
        for key in ("计划", "落地页链接", "域名", "软件号", "新PID", "出价"):
            if (row.get(key) or "") != (old_by_name[name].get(key) or ""):
                raise SystemExit(
                    f"config {name} {key} 不一致\n新: {row.get(key)!r}\n旧: {old_by_name[name].get(key)!r}"
                )
    print("ok config字段")

    sample = "美团外卖商家版"
    _eq(
        "计划列表",
        new_loader.list_config_plans(config_xlsx, sample),
        old.list_config_plans(config_xlsx, sample),
    )
    _eq(
        "产品资料",
        new_loader.load_product_meta(product_xlsx, sample),
        old.load_product_meta(product_xlsx, sample),
    )

    new_index, new_n = new_loader.load_product_details(detail_xlsx)
    old_index, old_n = old.load_product_details(detail_xlsx)
    _eq("详情条数", new_n, old_n)
    for name in ("微信", "美团外卖商家版"):
        new_detail = new_loader.lookup_product_detail(new_index, name)
        old_detail = old.lookup_product_detail(old_index, name)
        new_intro = "" if new_detail is None else new_detail.intro
        old_intro = "" if old_detail is None else old_detail.intro
        _eq(f"详情 {name}", new_intro, old_intro)

    conn = connect()
    try:
        with conn.cursor() as cur:
            cur.execute(
                """
                EXPLAIN SELECT pid FROM catalog_pid_pool
                WHERE status = '未用'
                ORDER BY sort_order
                LIMIT 1
                """
            )
            plan = cur.fetchall()
    finally:
        conn.close()
    keys = [row.get("key") for row in plan]
    if "ix_pid_status_order" not in keys:
        raise SystemExit(f"未用 PID 没有走索引：{plan}")
    print("ok PID索引", keys)

    before = new_loader.count_unused_pids(pid_csv)
    taken = new_loader.allocate_unused_pid(pid_csv)
    try:
        after = new_loader.count_unused_pids(pid_csv)
        if after != before - 1:
            raise SystemExit(f"领取 PID 后数量不对 {before} -> {after}，领到 {taken}")
        print(f"ok 领取PID {taken}，未用 {before} -> {after}")
    finally:
        restore = connect()
        try:
            with restore.cursor() as cur:
                cur.execute(
                    "UPDATE catalog_pid_pool SET status = '未用' WHERE pid = %s",
                    (int(taken),),
                )
            restore.commit()
        finally:
            restore.close()
    restored = new_loader.count_unused_pids(pid_csv)
    if restored != before:
        raise SystemExit(f"测试 PID 没有还回去：{restored}，原来 {before}")
    print("ok PID已归还")
    print("全部对照通过")
    return 0


if __name__ == "__main__":
    sys.exit(main())
