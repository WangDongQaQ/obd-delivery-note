import contextlib
import io
import json
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook, load_workbook

SKILL = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(SKILL / "scripts"))
import delivery_note as cli
import intent


class ArchiveTest(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.root = Path(folder.name)
        self.source = self.root / "final.json"
        self.out = self.root / "output"
        self.row = {"商品名": "新品杯", "品牌": "示例", "合作方": "示例工作室", "合作模式": "采购", "数量": 8,
                    "进货价": "6.50", "建议零售价": 18}

    def generate(self, source=None, *flags):
        args = ["--config", str(SKILL / "config.json"), "build", "--final", "--input",
                str(source or self.source), "--outdir", str(self.out), "--no-preview", *flags]
        with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
            cli.main(args)

    def test_final_split_modes_uses_input_terms_and_all_rows(self):
        purchase = dict(self.row, 颜色="红")
        consignment = dict(self.row, 合作模式="寄售", 数量=3, 我方分成="35.50%", 颜色="蓝")
        self.source.write_text(json.dumps([purchase, purchase, consignment]))
        with patch.object(cli, "load_stock", side_effect=AssertionError("完整商品不应强制查档")):
            self.generate()
        files = sorted(self.out.glob("*.xlsx"))
        self.assertEqual(len(files), 2)
        for file in files:
            wb = load_workbook(file, read_only=True)
            try:
                ws = wb.active
                if ws["D3"].value == "寄售":
                    self.assertIn("颜色=蓝", ws["A5"].value)
                    self.assertEqual((ws["D5"].value, ws["E5"].value), (.355, 3))
                else:
                    self.assertIn("颜色=红", ws["A5"].value)
                    self.assertEqual((ws["D5"].value, ws["E5"].value, ws["E6"].value), (6.5, 8, 8))
                    self.assertEqual(ws["B8"].value, 104)
            finally:
                wb.close()

    def test_own_intent_sheet_can_be_designated_final(self):
        path = self.root / "intent.xlsx"
        wb = Workbook()
        ws = wb.active
        ws.append(["意向补货单", "示例", "采购"])
        ws.append(intent.HEAD)
        ws.append(["蓝杯", 18, 6.5, None, 8, 52, "本次输入", "items#1"])
        ws.append(["合计", None, None, None, 8, 52])
        wb.save(path)
        wb.close()
        self.generate(path, "--partner", "示例工作室")
        read = load_workbook(next(self.out.glob("*.xlsx")), read_only=True)
        try:
            self.assertEqual((read.active["B2"].value, read.active["D5"].value, read.active["B7"].value),
                             ("示例", 6.5, 52))
        finally:
            read.close()

    def test_missing_mode_or_conflicting_numbers_block_entire_batch(self):
        for change in ({"合作模式": ""}, {"采购单价": 65}, {"票据": "示例", "qty": 80}):
            self.source.write_text(json.dumps([self.row, {**self.row, **change}]))
            with self.subTest(change=change), self.assertRaises(SystemExit):
                self.generate()
            self.assertFalse(self.out.exists())

    def test_missing_field_uses_same_mode_and_variant_stock_only(self):
        self.source.write_text(json.dumps([{**self.row, "颜色": "蓝", "进货价": None}]))
        stock = self.root / "stock.ndjson"
        base = {"货品|系列": "新品杯", "品牌": ["示例"], "合作方式": ["采购"], "颜色": "蓝",
                "单位采购成本（元）": 6.25, "零售价（元）": 99}
        stock.write_text("\n".join(json.dumps(r) for r in (
            dict(base, 颜色="红", **{"单位采购成本（元）": 65}), base,
            dict(base, 合作方式=["寄售"], **{"单位采购成本（元）": 66}))))
        self.generate(None, "--stock-ndjson", str(stock))
        read = load_workbook(next(self.out.glob("*.xlsx")), read_only=True)
        try:
            self.assertEqual((read.active["C5"].value, read.active["D5"].value), (18, 6.25))
        finally:
            read.close()

    def test_missing_name_and_ambiguous_share_stop(self):
        for row in ({"需求补货量": 3}, {"最终数量": 4},
                    {**self.row, "合作模式": "寄售", "寄售分成（供货方百分比）": "70%"}):
            self.source.write_text(json.dumps([self.row, row]))
            with self.subTest(row=row), self.assertRaises(SystemExit):
                self.generate()

    def test_mode_context_keeps_explicit_other_mode_and_final_amounts_win(self):
        rows = [{**self.row, "合作模式": "", "需求补货量": 11, "最终数量": 7},
                {**self.row, "合作模式": "寄售", "我方分成": "30%"}]
        self.source.write_text(json.dumps(rows))
        self.generate(None, "--mode", "采购")
        self.assertEqual(len(list(self.out.glob("*.xlsx"))), 2)
        read = load_workbook(next(self.out.glob("*采购清单.xlsx")), read_only=True)
        try:
            self.assertEqual(read.active["E5"].value, 7)
        finally:
            read.close()

    def test_duplicate_headers_stop_before_cells_are_collapsed(self):
        source = self.root / "order.csv"
        source.write_text("品牌,合作模式,产品名,数量,采购单价（元）,采购单价,建议零售价\n甲,采购,杯,2,33,3.3,40")
        with self.assertRaises(SystemExit):
            self.generate(source)
