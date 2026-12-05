import sys
import unittest
from decimal import Decimal
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
import intent


class PriceReviewTest(unittest.TestCase):
    def setUp(self):
        self.item = {"品牌": "山川", "品名": "杯", "合作模式": "采购"}
        self.record = {"SKU-品名": "杯", "品牌": [{"id": "brand1"}], "合作模式": ["采购"],
                       "进货价": "6.50", "单据日期": "2026-11-18", "record_id": "doc1"}

    def quote(self, item, *records):
        index = intent.history_index(records, {"brand1": "山川", "brand2": "河流"})
        return intent.prepare(item, index, "priceTable")

    def test_plain_historical_name_uses_confirmed_brand_and_mode(self):
        wrong = dict(self.record, 品牌=[{"id": "brand2"}], 进货价="55")
        other_mode = dict(self.record, 合作模式=["寄售"], 进货价="44")
        self.assertEqual(self.quote(self.item, wrong, self.record, other_mode)[4], Decimal("6.50"))
        with self.assertRaisesRegex(ValueError, "进货价缺失"):
            self.quote(self.item, wrong, other_mode)

    def test_sku_prefix_cannot_override_the_archived_brand(self):
        historical = dict(self.record, **{"SKU-品名": "错误前缀 · 杯"})
        self.assertEqual(self.quote(dict(self.item, 品名="错误前缀 · 杯"), historical)[4], Decimal("6.50"))
        with self.assertRaisesRegex(ValueError, "进货价缺失"):
            self.quote(dict(self.item, 品牌="错误前缀"), historical)

    def test_variant_columns_preserved_and_used_for_matching(self):
        red = dict(self.item, 颜色="红色", 规格="300ml")
        same = dict(self.record, 颜色="红色", 规格="300ml")
        blue = dict(self.record, 颜色="蓝色", 规格="300ml", 进货价=39)
        incomplete = dict(self.record, 颜色="红色", 进货价=34)
        result = self.quote(red, blue, incomplete, same)
        self.assertEqual(result[4], Decimal("6.50"))
        self.assertIn("颜色=红色", result[2])
        self.assertIn("规格=300ml", result[2])
        with self.assertRaisesRegex(ValueError, "进货价缺失"):
            self.quote(red, blue, incomplete, self.record)
        with self.assertRaisesRegex(ValueError, "进货价缺失"):
            self.quote(self.item, same, blue)

    def test_named_variants_require_exact_tokens(self):
        red = dict(self.item, 颜色="红色", 规格="300ml")
        red_sku = dict(self.record, **{"SKU-品名": "山川 · 杯-红色（300ml）"})
        wrong = dict(self.record, **{"SKU-品名": "山川 · 杯-粉红色（300ml）"})
        self.assertEqual(self.quote(red, red_sku, wrong)[4], Decimal("6.50"))
        with self.assertRaisesRegex(ValueError, "进货价缺失"):
            self.quote(red, wrong)

    def test_preserve_barcode_and_reject_conflicting_barcode(self):
        item = dict(self.item, 条码="00123")
        price = self.quote(item, dict(self.record, 商品条码="00123"))
        self.assertIn("条码=00123", price[2])
        for record in (dict(self.record, 商品条码="123"), self.record):
            with self.assertRaisesRegex(ValueError, "进货价缺失"):
                self.quote(item, record)

    def test_numeric_aliases_distinguish_conflicting_from_equivalent_values(self):
        with self.assertRaisesRegex(ValueError, "进货价=65.*采购单价=6.50"):
            self.quote(dict(self.item, 进货价=65, 采购单价="6.50"))
        price = self.quote(dict(self.item, 进货价="￥6.50", 采购单价=6.5))
        self.assertEqual(price[4], Decimal("6.50"))

    def test_latest_price_reports_receipt_status_without_filtering(self):
        older = dict(self.record, record_id="old", 单据日期="2026-11-16", 进货价=8, 收货确认=True)
        latest = dict(self.record, 收货确认=False)
        price = self.quote(self.item, older, latest)
        self.assertEqual(price[4], Decimal("6.50"))
        self.assertIn("doc1（未勾选收货确认）", price[6])
        self.assertNotIn("old", price[6])
        for record, label in ((older, "已确认收货"), (self.record, "收货状态未知")):
            self.assertIn(label, self.quote(self.item, record)[6])
