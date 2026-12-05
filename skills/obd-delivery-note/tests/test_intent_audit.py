import contextlib
import io
import json
import sys
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

from openpyxl import Workbook, load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
import intent


class IntentAuditTest(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.root = Path(folder.name)
        self.args = SimpleNamespace(partner="示例合作方", input=None, base=None, dry_run=False, outdir=self.root / "out")

    def generate(self, pull=None):
        def unexpected(*args):
            self.fail("已提供全部单价，不应读取历史表")
        with contextlib.redirect_stdout(io.StringIO()):
            intent.run({}, self.args, pull or unexpected, str)

    def test_second_brand_and_source_lines_survive_excel_round_trip(self):
        rows = "品牌：甲\n合作模式：采购\n产品名：杯\n数量：2\n进货价：5.20\n品牌：乙\n合作模式：采购\n商品：碗\n数量：3\n进货价：9.20"
        path = self.root / "需求.txt"
        path.write_text(rows)
        self.args.input = str(path)
        self.generate()
        actual = {}
        for output in self.args.outdir.rglob("*.xlsx"):
            book = load_workbook(output, read_only=True)
            try:
                ws = book.active
                actual[ws["B1"].value] = (ws["A3"].value, ws["E3"].value, ws["H3"].value)
            finally:
                book.close()
        self.assertEqual(actual, {"甲": ("杯", 2, "需求.txt 第 3 行"), "乙": ("碗", 3, "需求.txt 第 8 行")})

    def test_unrecognized_or_unassigned_text_has_source(self):
        for lines, point in (("品牌：甲\n货名：碗", 2), ("数量：3", 1),
                             ("品牌：甲\n合作模式：采购", 1), ("品牌：甲\n商品：", 2)):
            with self.subTest(lines=lines), self.assertRaisesRegex(ValueError, f"第 {point} 行"):
                intent.text_rows(lines, "语料")

    def test_conflicting_quantity_and_price_report_the_row(self):
        path = self.root / "需求.csv"
        self.args.input = str(path)
        for extra, values in (("qty", "3,2,5"), ("采购单价", "3,65,6.5")):
            header = "品牌,合作模式,商品,数量," + ("qty,进货价" if extra == "qty" else "进货价,采购单价")
            path.write_text(header + "\n甲,采购,杯," + values)
            with self.subTest(extra=extra), self.assertRaisesRegex(ValueError, r"需求.csv 第 2 行.*冲突"):
                self.generate()
        self.assertFalse(self.args.outdir.exists())

    def test_duplicate_names_and_unheaded_values_are_rejected(self):
        with self.assertRaisesRegex(ValueError, "重复表头"):
            intent.check_headers(("商品", "数量", "数量"), "表1")
        with self.assertRaisesRegex(ValueError, "没有表头"):
            intent.table_row(["商品"], ["水杯", 3], "第 2 行")
        with self.assertRaisesRegex(ValueError, "字段重复"):
            json.loads('{"数量":3,"数量":30}', object_pairs_hook=intent.unique_json_fields)

    def test_xlsx_preserves_sheet_and_row_even_with_blank_lines(self):
        path = self.root / "需求.xlsx"
        book = Workbook()
        book.active.title = "本批"
        book.active.append(["商品", "数量"])
        book.active.append([None, None])
        book.active.append(["水杯", 3])
        book.save(path)
        book.close()
        rows = intent.local_rows(path)
        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0].location, "需求.xlsx / 本批 第 3 行")

    def test_feishu_missing_quantity_schema_and_populated_alias(self):
        self.args.table_id = "tblDemand"
        self.args.base = "base"
        row = {"商品": "水杯", "合作模式": "采购", "品牌": "甲", "进货价": 3, "record_id": "recOne"}
        with self.assertRaisesRegex(ValueError, "没有需求数量字段"):
            self.generate(lambda *args: [row])
        self.generate(lambda *args: [dict(row, 需求补货量=None, 数量=2)])
        output = next(self.args.outdir.rglob("*.xlsx"))
        book = load_workbook(output, read_only=True)
        try:
            self.assertEqual((book.active["E3"].value, book.active["H3"].value), (2, "tblDemand / recOne"))
        finally:
            book.close()

    def test_incorrect_transformation_of_explicit_unit_blocks_batch(self):
        self.args.table_id = "tblDemand"
        self.args.base = "base"
        row = {"商品": "水杯", "合作模式": "采购", "品牌": "甲", "进货价": 3, "数量": 1}
        with patch.object(intent, "prepare", return_value=("甲", "采购", "水杯", None, 30, None, "本次输入")):
            with self.assertRaisesRegex(ValueError, "单价与本次输入不符"):
                self.generate(lambda *args: [row])
        self.assertFalse(self.args.outdir.exists())


if __name__ == "__main__":
    unittest.main()
