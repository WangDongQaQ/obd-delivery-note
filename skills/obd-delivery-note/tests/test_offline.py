#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""离线自测：不连飞书，只用 tests/fixtures 里的补货单 + 货品清单跑一遍，验证拆表、金额和预览。

用法：python3 tests/test_offline.py
"""
import json
import os
import shutil
import subprocess
import sys
import tempfile
import unittest
from copy import copy

from openpyxl import Workbook, load_workbook

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
RUN = os.path.join(ROOT, "scripts", "run.sh")
FIX = os.path.join(HERE, "fixtures")
CONFIG = os.path.join(ROOT, "config.json")
OFFLINE_ENV = dict(os.environ, OBD_DELIVERY_NOTE_NO_UPDATE="1")


def run_build(*args, config=CONFIG):
    cmd = ["bash", RUN, "--config", config, "build", "--stock-ndjson", os.path.join(FIX, "stock.ndjson"),
           "--date", "20261117", "--confirmed-quantity", *args]
    proc = subprocess.run(cmd, capture_output=True, text=True, env=OFFLINE_ENV)
    if proc.returncode != 0:
        raise AssertionError(f"build 失败：\n{proc.stdout}\n{proc.stderr}")
    return proc


def sheet(path):
    wb = load_workbook(path)
    return wb[wb.sheetnames[0]]


class DeliveryNoteOfflineTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tmp = tempfile.mkdtemp(prefix="obd-delivery-note-test-")
        cls.state = os.path.join(cls.tmp, "state")
        shutil.copy(os.path.join(FIX, "restock.ndjson"), cls.tmp)

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(cls.tmp, ignore_errors=True)

    def _build_restock(self):
        out = os.path.join(self.tmp, "restock-out")
        proc = run_build("--input", os.path.join(FIX, "restock.ndjson"), "--outdir", out,
                         "--state-dir", self.state)
        return out, proc.stdout

    def test_split_by_brand_and_mode(self):
        out, stdout = self._build_restock()
        names = sorted(os.path.basename(p) for p in os.listdir(out) if p.endswith(".xlsx"))
        self.assertEqual(names, sorted([
            "onbaordingland_青木制作_20261117_寄售清单.xlsx",
            "onbaordingland_松墨工作室_20261117_寄售清单.xlsx",
            "onbaordingland_松墨工作室_20261117_采购清单.xlsx",
            "onbaordingland_栖川文具_20261117_采购清单.xlsx",
        ]))
        # 数量为 0 的行不进表；报告最后列是 数量（件）
        self.assertIn("数量（件）", stdout)
        self.assertIn("4 张单", stdout)

    def test_explicit_config_controls_filename_prefix(self):
        with open(CONFIG, encoding="utf-8") as fh:
            config = json.load(fh)
        config["filename_prefix"] = "custom"
        config_path = os.path.join(self.tmp, "custom-config.json")
        with open(config_path, "w", encoding="utf-8") as fh:
            json.dump(config, fh)
        out = os.path.join(self.tmp, "custom-out")
        run_build("--input", os.path.join(FIX, "restock.ndjson"), "--outdir", out,
                  "--state-dir", self.state, "--no-preview", config=config_path)
        self.assertIn("custom_栖川文具_20261117_采购清单.xlsx", os.listdir(out))

    def test_values_consignment(self):
        out, _ = self._build_restock()
        ws = sheet(os.path.join(out, "onbaordingland_青木制作_20261117_寄售清单.xlsx"))
        self.assertEqual(ws["A1"].value, "onbaording.land 寄售进货单")
        self.assertEqual(ws["B2"].value, "青木制作")
        self.assertEqual(ws["D3"].value, "寄售")
        self.assertEqual([ws.cell(row=r, column=1).value for r in (5, 6)],
                         ["青木制作 · 色卡挂件", "青木制作 · 星形戒指"])
        self.assertEqual(ws["C5"].value, 48)
        self.assertAlmostEqual(ws["D5"].value, 0.2)
        self.assertIn("元", ws["C5"].number_format)
        self.assertIn("件", ws["E5"].number_format)
        self.assertEqual(ws["E5"].value, 20)
        self.assertEqual(ws["E6"].value, 5)
        # 合计：其他一次性费用 0 / 小计 25
        self.assertEqual(ws["A7"].value, "其他一次性费用（元）")
        self.assertEqual(ws["B7"].value, 0)
        self.assertEqual(ws["A8"].value, "小计（件）")
        self.assertEqual(ws["B8"].value, 25)
        self.assertIn("件", ws["B8"].number_format)

    def test_values_purchase(self):
        out, _ = self._build_restock()
        ws = sheet(os.path.join(out, "onbaordingland_栖川文具_20261117_采购清单.xlsx"))
        self.assertEqual(ws["A1"].value, "onbaording.land 采购进货单")
        self.assertEqual(ws["B2"].value, "栖川文具")
        self.assertEqual(ws["D3"].value, "采购")
        self.assertEqual(ws["C5"].value, 9.5)
        self.assertAlmostEqual(ws["D5"].value, 4.25)
        self.assertEqual(ws["E5"].value, 30)
        # 只有 1 款：合计区在 6/7/8 行；订单金额 = 30 × 4.25
        self.assertEqual(ws["A6"].value, "其他费用（元）")
        self.assertEqual(ws["A7"].value, "订单金额（元）")
        self.assertAlmostEqual(ws["B7"].value, 127.5)
        self.assertEqual(ws["A8"].value, "数量（件）")
        self.assertEqual(ws["B8"].value, 30)
        self.assertIn("件", ws["B8"].number_format)
        self.assertIn("元", ws["B7"].number_format)

    def test_preview_png(self):
        out, _ = self._build_restock()
        previews = os.listdir(os.path.join(out, "预览"))
        self.assertTrue(any(p.endswith(".png") for p in previews))
        png = os.path.join(out, "预览", "onbaordingland_青木制作_20261117_寄售清单.png")
        self.assertTrue(os.path.exists(png))
        self.assertGreater(os.path.getsize(png), 5000)

    def test_text_input_only_names(self):
        txt = os.path.join(self.tmp, "items.txt")
        with open(txt, "w", encoding="utf-8") as fh:
            fh.write("青木制作 · 星形戒指 × 5\n色卡挂件 6\n")
        out = os.path.join(self.tmp, "text-out")
        proc = run_build("--partner", "青木制作", "--input", txt, "--outdir", out, "--state-dir", self.state, "--no-preview")
        self.assertIn("1 张单", proc.stdout)
        files = [p for p in os.listdir(out) if p.endswith(".xlsx")]
        self.assertEqual(len(files), 1)
        ws = sheet(os.path.join(out, files[0]))
        self.assertEqual(ws["B2"].value, "青木制作")
        self.assertEqual(ws["D3"].value, "寄售")
        self.assertEqual(ws["E5"].value, 5)
        self.assertEqual(ws["E6"].value, 6)
        self.assertAlmostEqual(ws["D5"].value, 0.2)

    def test_supplier_feedback_overrides_order_and_preserves_template(self):
        source = os.path.join(self.tmp, "反馈.xlsx")
        wb = Workbook()
        ws = wb.active
        ws.append(["品牌", "青木制作 / 栖川文具"])
        ws.append(["品名", "品牌", "合作模式", "数量", "备注", "实收数量", *([None] * 7), "发货数量"])
        sample = ["细字替芯 粉色", "栖川文具", "采购", 30, "30+1 备用", 0, *([None] * 7), 7]
        ws.append(sample)
        ws.append(sample)
        ws.append(["星形戒指", "青木制作", "寄售", 10, "赠送 1 件", *([None] * 8), 0])
        ws.append(["色卡挂件", "青木制作", "寄售", 20, "待反馈", *([None] * 8), None])
        wb.save(source)

        out = os.path.join(self.tmp, "feedback-out")
        proc = run_build("--partner", "栖川文具", "--input", source, "--outdir", out, "--state-dir", self.state, "--no-preview")
        files = [p for p in os.listdir(out) if p.endswith(".xlsx")]
        self.assertEqual(files, ["onbaordingland_栖川文具_20261117_采购清单.xlsx"])
        final = sheet(os.path.join(out, files[0]))
        self.assertEqual(final["E5"].value, 7)
        self.assertEqual(final["F5"].value, "30+1 备用")
        self.assertEqual(final["A6"].value, "其他费用（元）")
        self.assertEqual(final["B7"].value, 29.75)
        self.assertFalse(any(cell.value is not None for row in final.iter_rows(min_col=7) for cell in row))
        self.assertIn("待核实实发数量", proc.stdout)
        self.assertIn("色卡挂件", proc.stdout)
        self.assertIn("重复行已合并", proc.stdout)

        with open(CONFIG, encoding="utf-8") as fh:
            config = json.load(fh)
        candidates = (os.path.join(ROOT, os.path.expanduser(directory), config["templates"]["采购"])
                      for directory in config["template_dirs"])
        template = sheet(next(p for p in candidates if os.path.exists(p)))
        self.assertEqual([c.value for c in final[4][:6]], [c.value for c in template[4][:6]])
        self.assertEqual([copy(c.alignment) for c in final[4][:6]], [copy(c.alignment) for c in template[4][:6]])
        self.assertEqual([(k, d.width) for k, d in final.column_dimensions.items()],
                         [(k, d.width) for k, d in template.column_dimensions.items()])
        self.assertEqual({str(v) for v in final.merged_cells.ranges},
                         {"A1:F1", "D2:F2", "D3:F3", "B6:F6", "B7:F7", "B8:F8"})

class ConsignmentDepositTest(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory(prefix="obd-deposit-")
        self.addCleanup(folder.cleanup)
        self.root = folder.name
        self.stock = os.path.join(self.root, "stock.ndjson")
        self.brand = "样品纸社"
        self.item = {"brand": self.brand, "mode": "寄售", "name": "测试便签", "shipped_qty": 5}
        with open(self.stock, "w", encoding="utf-8") as fh:
            row = {"品牌":[self.brand], "货品|系列":"测试便签", "record_id":"recFixture",
                   "合作方式":["寄售"], "零售价（元）":80, "采购折扣率":0.6, "门店分成率":0.4}
            fh.write(json.dumps(row, ensure_ascii=False) + "\n")

    def json_source(self, terms=None, items=None):
        data = {"items":items or [self.item]}
        if terms is not None:
            data["deposits"] = {self.brand:terms}
        filename = os.path.join(self.root, "输入.json")
        with open(filename, "w", encoding="utf-8") as fh:
            json.dump(data, fh, ensure_ascii=False)
        return filename

    def generate(self, source):
        proc = subprocess.run(["bash", RUN, "--config", CONFIG, "build", "--partner", self.brand, "--input", source, "--no-preview",
                               "--outdir", self.root, "--stock-ndjson", self.stock,
                               "--state-dir", self.root, "--date", "20261201"],
                              text=True, capture_output=True, env=OFFLINE_ENV)
        return proc

    def verify_amount(self, source, expected=None):
        proc = self.generate(source)
        self.assertEqual(proc.returncode, 0, proc.stderr)
        book = load_workbook(os.path.join(self.root, f"onbaordingland_{self.brand}_20261201_寄售清单.xlsx"))
        self.addCleanup(book.close)
        ws = book.active
        by_label = {row[0].value:row for row in ws.iter_rows()}
        self.assertEqual(by_label["其他一次性费用（元）"][1].value, 0)
        self.assertEqual(ws["D5"].value, 0.4)
        self.assertIn("%", ws["D5"].number_format)
        if expected is None:
            self.assertNotIn("押金（元）", by_label)
            self.assertFalse(any("待确认" in str(v) for row in ws.values for v in row))
        else:
            cell = by_label["押金（元）"][1]
            self.assertEqual(cell.value, expected)
            self.assertEqual(cell.data_type, "n")
            self.assertNotIn("%", cell.number_format)
        return ws

    def test_excel_percent_is_money_in_export(self):
        for percent, fmt in ((0.3, "0%"), ("30%", "General")):
            with self.subTest(percent=percent):
                wb = Workbook()
                ws = wb.active
                ws.append(["品名", "品牌", "合作模式", "发货数量"])
                ws.append(["测试便签", self.brand, "寄售", 5])
                ws.append(["押金", percent])
                ws["B3"].number_format = fmt
                ws.append(["押金基数", 400])
                ws.append(["押金范围", "按单"])
                file = os.path.join(self.root, "发货.xlsx")
                wb.save(file)
                wb.close()
                result = self.verify_amount(file, 120)
                self.assertTrue(any(v == "按单" for row in result.values for v in row))

    def test_fixed_restock_and_waiver(self):
        self.verify_amount(self.json_source({"amount": 100.25}), 100.25)
        self.verify_amount(self.json_source(items=[dict(self.item, note="补货")]))
        self.verify_amount(self.json_source(items=[dict(self.item, note="补货，无押金操作")]))
        self.verify_amount(self.json_source({"amount": 0}))

    def test_percentage_uses_agreed_basis_and_rounds_once(self):
        for base, expected in ((400, 120), ("实发零售货值", 120), ("实发结算货值", 72), (10.05, 3.02)):
            with self.subTest(base=base):
                self.verify_amount(self.json_source({"rate":"30%", "base":base}, [self.item, self.item]), expected)

    def test_incomplete_or_conflicting_charge_does_not_export(self):
        for terms in ({"rate":"30%"}, {"rate":"30%", "base":400, "amount":12}):
            proc = self.generate(self.json_source(terms))
            self.assertNotEqual(proc.returncode, 0)
            self.assertIn("押金", proc.stderr)
            self.assertFalse(any(name.endswith("清单.xlsx") for name in os.listdir(self.root)))


if __name__ == "__main__":
    unittest.main(verbosity=2)
