"""正式单要能分别追溯品牌、合作方，拆单和审核都不能混用二者。"""
import contextlib
import io
import json
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from openpyxl import load_workbook

SKILL = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(SKILL / "scripts"))
import delivery_note as cli
from intent import BRAND_TABLE, PRICE_TABLE
from partner import PARTNER_TABLE


class FormalPartnerTest(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        self.source = self.root / "输入.json"
        self.cfg = cli.load_config(str(SKILL / "config.json"))
        self.item = {"品牌": "松纸", "商品名": "格本", "进货价": 2.5, "建议零售价": 6, "数量": 8, "合作模式": "采购"}

    def run_final(self, source=None, out="归档", *flags):
        args = ["build", "--final", "--input", str(source or self.source),
                "--outdir", str(self.root / out), "--no-preview", *flags]
        with patch.object(cli, "load_config", return_value=self.cfg), contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
            cli.main(args)
        return sorted((self.root / out).glob("*.xlsx"))

    def test_partners_split_and_read_back_on_archive(self):
        data = [dict(self.item, 合作方="杨老师"), dict(self.item, 合作方="林老师", 数量=3)]
        self.source.write_text(json.dumps(data))
        paths = self.run_final(None, "输出", "--json-out", str(self.root / "report.json"))
        self.assertEqual(len(paths), 2)
        report = json.loads((self.root / "report.json").read_text())
        self.assertEqual({(f["brand"], f["partner"], f["qty"]) for f in report["files"]},
                         {("松纸", "杨老师", 8), ("松纸", "林老师", 3)})
        for path in paths:
            book = load_workbook(path)
            try:
                ws = book.active
                self.assertEqual(ws["B2"].value, "松纸")
                self.assertIn(ws["D2"].value, path.name)
                self.assertEqual(ws["C2"].value, "合作方")
            finally:
                book.close()
            copied, = self.run_final(path, path.stem)
            self.assertEqual(copied.name, path.name)

    def test_our_two_partner_intent_files_keep_the_partner_when_archived(self):
        self.source.write_text(json.dumps([dict(self.item, 合作方="甲老师"), dict(self.item, 合作方="乙老师", 数量=3)]))
        intends = self.root / "意向"
        with patch.object(cli, "load_config", return_value=self.cfg), contextlib.redirect_stdout(io.StringIO()):
            cli.main(["plan", "--input", str(self.source), "--outdir", str(intends)])
        partners = {}
        for path in intends.rglob("*.xlsx"):
            archived, = self.run_final(path, path.stem)
            book = load_workbook(archived, read_only=True)
            try:
                ws = book.active
                self.assertEqual(ws["B2"].value, "松纸")
                partners[ws["D2"].value] = ws["E5"].value
            finally:
                book.close()
        self.assertEqual(partners, {"甲老师": 8, "乙老师": 3})

    def test_brand_record_link_follows_archived_order(self):
        self.source.write_text(json.dumps([{**self.item, "品牌": [{"id": "brandA"}]}]))
        tables = {
            BRAND_TABLE: [{"record_id": "brandA", "品牌名称": "松纸", "进货单": [{"id": "orderA"}]}],
            PRICE_TABLE: [{"record_id": "orderA", "SKU-品名": "格本", "合作模式": ["采购"],
                           "品牌": [{"id": "brandA"}], "供货方": [{"id": "partnerA"}]}],
            PARTNER_TABLE: [{"record_id": "partnerA", "合作方名称": "纸业合作社"}]}
        def read(cfg, base, table, **kw):
            self.assertEqual(base, "baseFixture")
            return tables[table]
        with patch.object(cli, "pull_base_records", side_effect=read):
            archived, = self.run_final(None, "归档", "--base", "https://test.feishu.cn/base/baseFixture")
        book = load_workbook(archived)
        try:
            self.assertEqual((book.active["B2"].value, book.active["D2"].value), ("松纸", "纸业合作社"))
        finally:
            book.close()

    def test_partner_tagged_stock_cannot_supply_another_partners_price(self):
        self.source.write_text(json.dumps([{**self.item, "合作方": "甲方", "进货价": None}]))
        base = {"品牌": ["松纸"], "合作方式": ["采购"], "货品|系列": "格本", "零售价（元）": 6}
        rows = [{**base, "合作方": "乙方", "单位采购成本（元）": 33, "进货时间": "2027-01-02"},
                {**base, "合作方": "甲方", "单位采购成本（元）": 2.5, "进货时间": "2027-01-01"}]
        stock = self.root / "stock.ndjson"
        stock.write_text("\n".join(json.dumps(r) for r in rows))
        archived, = self.run_final(None, "出单", "--stock-ndjson", str(stock))
        book = load_workbook(archived, read_only=True)
        try:
            self.assertEqual((book.active["D2"].value, book.active["D5"].value), ("甲方", 2.5))
        finally:
            book.close()

    def test_only_supplier_and_exact_sku_can_resolve_archival_brand(self):
        self.source.write_text(json.dumps([{**self.item, "品牌": None, "合作方": "纸业合作社"}]))
        tables = {
            BRAND_TABLE: [{"record_id": "brandA", "品牌名称": "松纸", "进货单": [{"id": "orderA"}]},
                          {"record_id": "brandB", "品牌名称": "示例二", "进货单": [{"id": "orderB"}]}],
            PARTNER_TABLE: [{"record_id": "partnerA", "合作方名称": "纸业合作社"}],
            PRICE_TABLE: [{"record_id": "orderA", "品牌": [{"id": "brandA"}], "供货方": [{"id": "partnerA"}],
                           "SKU-品名": "格本", "合作模式": ["采购"]},
                          {"record_id": "orderB", "品牌": [{"id": "brandB"}], "供货方": [{"id": "partnerA"}],
                           "SKU-品名": "周历", "合作模式": ["采购"]}]}
        def records(cfg, base, table, **kw):
            return tables[table]
        with patch.object(cli, "pull_base_records", side_effect=records):
            archived, = self.run_final(None, "判定", "--base", "baseFixture")
            tables[PRICE_TABLE][1]["SKU-品名"] = "格本"
            with self.assertRaises(SystemExit):
                self.run_final(None, "歧义", "--base", "baseFixture")
        book = load_workbook(archived, read_only=True)
        try:
            self.assertEqual((book.active["B2"].value, book.active["D2"].value), ("松纸", "纸业合作社"))
        finally:
            book.close()
        self.assertFalse((self.root / "歧义").exists())

    def test_local_final_can_pin_one_of_two_suppliers_for_same_sku(self):
        tables = {
            BRAND_TABLE: [{"record_id": "brandA", "品牌名称": "松纸", "进货单": [{"id": "orderA"}, {"id": "orderB"}]}],
            PARTNER_TABLE: [{"record_id": "partnerA", "合作方名称": "甲老师"}, {"record_id": "partnerB", "合作方名称": "乙老师"}],
            PRICE_TABLE: [{"record_id": "order" + n, "品牌": [{"id": "brandA"}], "供货方": [{"id": "partner" + n}],
                           "SKU-品名": "格本", "合作模式": ["采购"]} for n in ("A", "B")]}
        def records(cfg, base, table, **kw):
            return tables[table]
        with patch.object(cli, "pull_base_records", side_effect=records):
            for key in ("进货单记录ID", "进货单记录id"):
                self.source.write_text(json.dumps([{**self.item, key: "orderB"}]))
                path, = self.run_final(None, "指定", "--base", "baseFixture")
                book = load_workbook(path, read_only=True)
                try:
                    self.assertEqual((book.active["B2"].value, book.active["D2"].value), ("松纸", "乙老师"))
                finally:
                    book.close()

    def test_supplier_is_not_used_as_brand_and_missing_partner_never_defaults_to_brand(self):
        for item in (self.item, {**self.item, "供货商": "老师", "品牌": None}):
            self.source.write_text(json.dumps([item]))
            with self.subTest(item=item), self.assertRaises(SystemExit):
                self.run_final()
        self.assertFalse((self.root / "归档").exists())

    def test_brand_wide_deposit_cannot_be_repeated_on_two_partner_orders(self):
        line = {**self.item, "合作模式": "寄售", "我方分成": "30%"}
        data = {"items": [dict(line, 合作方="甲老师"), dict(line, 合作方="乙老师")],
                "deposits": {"松纸": {"amount": 100}}}
        self.source.write_text(json.dumps(data))
        with self.assertRaises(SystemExit):
            self.run_final()
        self.assertFalse((self.root / "归档").exists())
