"""正式采购单的金额只依赖实际采购成本和实发数。"""
import contextlib
import io
import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

from openpyxl import load_workbook

SKILL = Path(__file__).resolve().parents[1]


sys.path.insert(0, str(SKILL / "scripts"))
from delivery_note import pick_stock_row


class FormalPurchaseTest(unittest.TestCase):
    def test_different_purchase_costs_still_block(self):
        sample = {"合作方式": ["采购"], "零售价（元）": 5, "单位采购成本（元）": 3}
        other = {**sample, "单位采购成本（元）": 4}
        with contextlib.redirect_stderr(io.StringIO()), self.assertRaises(SystemExit):
            pick_stock_row([sample, other], "采购")


    def test_purchase_ignores_unrelated_discount_and_share(self):
        stock = {"品牌": ["示例"], "货品|系列": "替芯", "合作方式": ["采购"],
                 "零售价（元）": 5.4, "单位采购成本（元）": 3.95,
                 "采购折扣率": 0.731481, "门店分成率": "不适用"}
        item = {"品牌": "示例", "合作方": "示例工作室", "品名": "替芯", "实发数量": 3, "合作模式": "采购"}
        with tempfile.TemporaryDirectory() as folder:
            base = Path(folder)
            source = base / "items.json"
            source.write_text(json.dumps([item]), encoding="utf-8")
            archive = base / "stock.ndjson"
            same_cost = dict(stock, 采购折扣率=0.72, 门店分成率="20%")
            archive.write_text("\n".join(json.dumps(r) for r in (stock, same_cost)) + "\n", encoding="utf-8")
            output = base / "output"
            result = subprocess.run(
                [sys.executable, str(SKILL / "scripts/delivery_note.py"),
                 "--config", str(SKILL / "config.json"), "build",
                 "--input", str(source), "--stock-ndjson", str(archive),
                 "--outdir", str(output), "--state-dir", str(base / "state"), "--no-preview"],
                capture_output=True, text=True,
            )
            self.assertEqual(result.returncode, 0, result.stderr)
            book = load_workbook(next(output.glob("*.xlsx")), read_only=True)
            try:
                ws = book.active
                self.assertEqual((ws["D5"].value, ws["E5"].value, ws["B7"].value), (3.95, 3, 11.85))
            finally:
                book.close()
