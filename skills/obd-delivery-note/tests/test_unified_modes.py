import contextlib
import io
import sys
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace

from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
import intent


class UnifiedModeTest(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.args = SimpleNamespace(partner="示例合作方", input=None, table_id="tblDemand", base="example",
                                    outdir=Path(folder.name), dry_run=False, allow_missing_price=True)
        self.request = {"品牌": [{"id": "recBrand"}], "品牌（检索）": ["示例"],
                        "商品名称": "笔", "需求补货量": 2}
        self.tables = {
            "tblDemand": [dict(self.request, 合作方式=[mode], record_id=record)
                          for mode, record in [("采购", "recBuy"), ("寄售", "recConsign")]],
            intent.PRICE_TABLE: [
                {"供货方": "示例合作方", "品牌": [{"id": "recBrand"}], "SKU-品名": "示例 · 笔", "合作模式": [mode],
                 "record_id": record, "单据日期": date, "进货价": price}
                for mode, record, date, price in [("采购", "recBuyPrice", "2026-11-02", 5),
                                                   ("寄售", "recConsignPrice", "2026-11-01", 6)]],
            intent.BRAND_TABLE: [{"record_id": "recBrand", "品牌名称": "示例"}],
        }

    def generate(self):
        with contextlib.redirect_stdout(io.StringIO()):
            intent.run({}, self.args, lambda cfg, base, table: self.tables[table], str)

    def test_one_brand_and_sku_split_by_input_row_mode(self):
        self.generate()
        sheets = {}
        for path in self.args.outdir.rglob("*.xlsx"):
            book = load_workbook(path, read_only=True)
            try:
                ws = book.active
                self.assertEqual(ws["B1"].value, "示例")
                self.assertEqual(ws.max_row, 4)
                self.assertIn(ws["C1"].value, path.name)
                sheets[ws["C1"].value] = (ws["C3"].value, ws["E3"].value, ws["H3"].value)
            finally:
                book.close()
        self.assertEqual(sheets, {"采购": (5, 2, "tblDemand / recBuy"),
                                  "寄售": (6, 2, "tblDemand / recConsign")})

    def test_blank_price_approval_cannot_supply_or_resolve_a_mode(self):
        for fields in ({}, {"合作方式": ["混合"]}, {"合作方式": ["采购", "寄售"]},
                       {"合作方式": ["采购"], "合作模式": "寄售"}):
            with self.subTest(fields=fields):
                self.tables["tblDemand"] = [dict(self.request, record_id="recUnknown", **fields)]
                with self.assertRaisesRegex(ValueError, "recUnknown.*合作"):
                    self.generate()
                self.assertFalse(list(self.args.outdir.rglob("*.xlsx")))
