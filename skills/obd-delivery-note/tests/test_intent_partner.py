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
from partner import PARTNER_TABLE


class IntentPartnerTest(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.args = SimpleNamespace(input=None, base="base", demand_base="base", table_id="tblDemand",
                                    view_id=None, outdir=Path(temp.name), dry_run=False, allow_missing_price=False)
        self.line = {"商品": "书签", "数量": 2, "品牌": [{"id": "br"}], "合作方式": ["采购"]}
        history = {"品牌": [{"id": "br"}], "合作模式": ["采购"], "SKU-品名": "甲 · 书签"}
        self.tables = {
            "tblDemand": [],
            intent.BRAND_TABLE: [{"record_id": "br", "品牌名称": "甲", "进货单": [{"id": "o1"}, {"id": "o2"}]}],
            intent.PRICE_TABLE: [dict(history, record_id="o1", 供货方=[{"id": "p1"}], 单据日期="2026-10-01", 进货价=3.25),
                                 dict(history, record_id="o2", 供货方=[{"id": "p2"}], 单据日期="2026-11-01", 进货价=5)],
            PARTNER_TABLE: [{"record_id": "p1", "合作方名称": "书店"}, {"record_id": "p2", "合作方名称": "工作室"}],
        }

    def generate(self):
        with contextlib.redirect_stdout(io.StringIO()):
            intent.run({}, self.args, lambda cfg, base, table, **kwargs: self.tables[table], str)

    def test_two_suppliers_split_and_never_borrow_latest_price_from_the_other(self):
        self.tables["tblDemand"] = [dict(self.line, record_id="d1", 进货单记录ID="o1"),
                                    dict(self.line, record_id="d2", 进货单记录ID="o2")]
        self.generate()
        result = {}
        for path in self.args.outdir.rglob("*.xlsx"):
            book = load_workbook(path, read_only=True)
            try:
                sheet = book.active
                self.assertEqual((sheet["B1"].value, sheet["D1"].value), ("甲", "合作方"))
                result[sheet["E1"].value] = (sheet["C3"].value, sheet["F3"].value, sheet["E4"].value)
            finally:
                book.close()
        self.assertEqual(result, {"书店": (3.25, 6.5, 2), "工作室": (5, 10, 2)})

    def test_no_guess_between_two_supplier_archives(self):
        self.tables["tblDemand"] = [dict(self.line, record_id="unknown", 进货价=7)]
        self.args.allow_missing_price = True
        with self.assertRaisesRegex(ValueError, "多个合作方"):
            self.generate()
        self.assertFalse(list(self.args.outdir.rglob("*.xlsx")))

    def test_text_accepts_partner_before_brand(self):
        rows = intent.text_rows("合作方：书店\n品牌：甲\n合作模式：采购\n商品：笔\n数量：2", "本次消息")
        self.assertEqual((rows[0]["品牌"], rows[0]["合作方"]), ("甲", "书店"))
