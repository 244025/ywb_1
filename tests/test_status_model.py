# -*- coding: utf-8 -*-
"""产品状态只控制启用/禁用；上线次数区分首轮和后续轮次。"""

from __future__ import annotations

import sys
import unittest
from pathlib import Path
from unittest.mock import patch

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

import catalog_db  # noqa: E402
from data_loader import infer_upload_count  # noqa: E402


class ProductStatusModelTests(unittest.TestCase):
    def test_first_round_contains_enabled_products_with_zero_uploads_only(self):
        rows = [
            {"name": "首轮产品", "status": "启用", "upload_count": 0},
            {"name": "已上线产品", "status": "启用", "upload_count": 2},
            {"name": "禁用产品", "status": "禁用", "upload_count": 0},
        ]
        with patch("catalog_db._fetchall", return_value=rows):
            products = catalog_db.load_product_list(
                status_filter="启用", max_upload_count=0
            )
        self.assertEqual(products, ["首轮产品"])

    def test_next_round_contains_enabled_products_with_upload_history(self):
        rows = [
            {"name": "首轮产品", "status": "启用", "upload_count": 0},
            {"name": "已上线产品", "status": "启用", "upload_count": 2},
            {"name": "禁用产品", "status": "禁用", "upload_count": 2},
        ]
        with patch("catalog_db._fetchall", return_value=rows):
            products = catalog_db.load_product_list(
                status_filter="启用", min_upload_count=1
            )
        self.assertEqual(products, ["已上线产品"])

    def test_legacy_product_states_import_as_enabled_or_disabled(self):
        rows = catalog_db.rows_from_xlsx_records(
            "products",
            [
                {"产品名": "旧待上线", "状态": "待上线"},
                {"产品名": "旧已上线", "状态": "已上线"},
                {"产品名": "旧禁用", "状态": "禁用"},
                {"产品名": "360旧待上线", "状态": "待上线"},
            ],
        )
        self.assertEqual(
            [row["status"] for row in rows],
            ["启用", "启用", "禁用", "禁用"],
        )
        self.assertEqual(rows[1]["upload_count"], 1)

    def test_enablement_does_not_infer_an_upload_round(self):
        self.assertEqual(infer_upload_count("新产品", "启用", set()), 0)
        self.assertEqual(
            infer_upload_count(
                "已有产品", "启用", {"已有产品-cpc-3"}
            ),
            3,
        )


if __name__ == "__main__":
    unittest.main()
