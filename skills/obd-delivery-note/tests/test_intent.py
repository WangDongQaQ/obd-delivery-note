import contextlib
import io
import sys
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
import intent


class IntentTest(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.root = Path(folder.name)
        self.history = [{"供货方": "示例合作方", "SKU-品名": "甲 · 蓝色", "合作模式": ["采购"], "进货价": "4.25",
                         "建议零售价": 8, "单据日期": "2026-10-16", "record_id": "recA"}]
        self.rows = [{"品牌": "甲", "产品名": "蓝色", "数量": 3, "合作模式": "采购"},
                     {"品牌": "乙", "产品名": "蓝色", "数量": 2, "合作模式": "寄售",
                      "进货价": "0.75", "我方分成": "30.50%"}]
        self.args = SimpleNamespace(partner="示例合作方", dry_run=False, input=None, base="test", table_id="tblFixture", outdir=self.root / "out")

    def generate(self):
        calls = []
        def fetch(cfg, base, table):
            self.assertEqual(base, "test")
            calls.append(table)
            return self.rows if table == "tblFixture" else self.history
        with contextlib.redirect_stdout(io.StringIO()):
            intent.run({}, self.args, fetch, str)
        return calls

    def test_lookup_by_id_round_trip(self):
        self.assertEqual(self.generate(), ["tblFixture", intent.PRICE_TABLE])
        files = sorted(self.args.outdir.rglob("*.xlsx"))
        self.assertEqual(len(files), 2)
        for path, brand, cost, total in zip(files, ("甲", "乙"), (4.25, 0.75), (12.75, 1.5)):
            wb = load_workbook(path)
            ws = wb.active
            self.assertEqual((ws["B1"].value, ws["C3"].value, ws["F4"].value), (brand, cost, total))
            if brand == "乙":
                self.assertEqual((ws["D3"].value, ws["D3"].number_format), (0.305, "0.00%"))
            else:
                self.assertIn("recA", ws["G3"].value)
            wb.close()

    def test_brand_alias_must_be_supported_by_a_link(self):
        record = dict(self.history[0], 品牌=[{"id": "fixtureBrand"}])
        index = intent.history_index([record], {"fixtureBrand": "甲工作室"})
        for name in ("蓝色", "甲 · 蓝色"):
            row = {"品牌（检索）": "甲工作室", "商品名称": name, "合作模式": "采购"}
            self.assertEqual(intent.prepare(row, index, "fixtureTable")[4], 4.25)
        with self.assertRaises(ValueError):
            intent.prepare(dict(row, 品牌=[{"id": "otherBrand"}]), index, "fixtureTable")

    def test_bad_decimal_and_percentage_are_rejected(self):
        for raw, kind in (("4,25", "金额"), ("4.255", "金额"), ("30", "分成"), ("0.5", "数量")):
            with self.subTest(raw=raw), self.assertRaises(ValueError):
                intent.numeric(raw, kind)

    def test_conflicts_missing_variants_and_unresolved_quantity(self):
        self.history.append(dict(self.history[0], 进货价=42.5))
        self.rows.extend([dict(self.rows[0], 产品名="红色"), dict(self.rows[0], 数量="20待定")])
        with self.assertRaises(ValueError) as err:
            self.generate()
        for text in ("多个值", "历史进货价缺失", "20待定"):
            self.assertIn(text, str(err.exception))
        self.assertFalse(self.args.outdir.exists())

    def test_latest_nonempty_price_uses_business_date(self):
        history = [dict(self.history[0], 单据日期=date, 进货价=price, record_id=rid)
                   for date, price, rid in [("2026-11-27", None, "recBlank"),
                                            ("2026-10-11", 10, "recOld"),
                                            ("2026-11-18", 12, "recUsed")]]
        unit, date, ids = intent.latest_field(history, "进货价", "金额")
        self.assertEqual((unit, str(date), ids), (12, "2026-11-18", ["recUsed"]))
        history[0]["进货价"] = 0
        with self.assertRaisesRegex(ValueError, "为零"):
            intent.prepare(self.rows[0], intent.history_index(history, {}), "fixtureTable")
        history[0]["单据日期"] = None
        with self.assertRaisesRegex(ValueError, "日期不明"):
            intent.latest_field(history, "进货价", "金额")

    def test_written_decimal_error_blocks_batch(self):
        original = intent.write_sheet
        def corrupt(path, brand, mode, lines, partner):
            original(path, brand, mode, lines, partner)
            if brand == "乙":
                book = load_workbook(path)
                book.active["C3"] = 7.5
                book.save(path)
                book.close()
        with patch.object(intent, "write_sheet", corrupt), self.assertRaisesRegex(ValueError, "C3"):
            self.generate()
        self.assertEqual(list(self.args.outdir.iterdir()), [])

    def test_text_preserves_repeated_products(self):
        self.args.input = str(self.root / "items.txt")
        Path(self.args.input).write_text("品牌：甲\n合作模式：采购\n产品名：蓝色\n进货价：4.25\n数量：3\n产品名：蓝色\n进货价：4.25\n数量：2")
        self.assertEqual(self.generate(), [])
        book = load_workbook(next(self.args.outdir.rglob("*.xlsx")))
        self.assertEqual(book.active["E5"].value, 5)
        book.close()


if __name__ == "__main__":
    unittest.main()
