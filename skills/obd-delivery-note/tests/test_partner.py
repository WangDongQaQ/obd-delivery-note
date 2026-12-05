import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
from partner import PartnerResolver, partner_input


def link(*ids):
    return [{"id": i} for i in ids]


class PartnerTest(unittest.TestCase):
    def setUp(self):
        self.brands = [{"record_id": "b", "品牌名称": "绘本社", "进货单": link("o1", "o2", "o3")}]
        self.orders = [
            {"record_id": "o1", "品牌": link("b"), "供货方": link("p"), "合作模式": ["采购"], "SKU-品名": "绘本社 · 春日"},
            {"record_id": "o2", "品牌": link("b"), "供货方": link("q"), "合作模式": ["采购"], "SKU-品名": "海滩"},
            {"record_id": "o3", "品牌": link("b"), "供货方": link("q"), "合作模式": ["寄售"], "SKU-品名": "绘本社 · 春日"},
        ]
        self.partners = [
            {"record_id": "p", "合作方名称": "样例工作室", "收款账户名": "无关姓名"},
            {"record_id": "q", "合作方名称": "另一家工作室"},
        ]

    def resolver(self):
        return PartnerResolver({}, None, brands=self.brands, orders=self.orders, partners=self.partners)

    def test_resolves_by_real_brand_order_partner_links_and_mode(self):
        r = self.resolver()
        self.assertEqual(r.brand_for_id("b"), "绘本社")
        self.assertEqual(r.resolve("绘本社", "采购", "春日"), "样例工作室")
        self.assertEqual(r.resolve("绘本社", "寄售", "春日"), "另一家工作室")
        self.assertEqual(r.resolve("绘本社", "采购", "海滩"), "另一家工作室")
        self.assertTrue(r.matches_partner(self.orders[0], "样例工作室"))
        self.assertFalse(r.matches_partner(self.orders[1], "样例工作室"))
        self.assertFalse(r.matches_partner({"供货方（原档案）": link("q")}, "另一家工作室"))

    def test_only_one_eligible_partner_can_supply_unspecified_new_sku(self):
        r = self.resolver()
        self.assertEqual(r.resolve("绘本社", "寄售", "新品"), "另一家工作室")
        with self.assertRaisesRegex(ValueError, "多个合作方"):
            r.resolve("绘本社", "采购", "新品")

    def test_explicit_arrangement_and_binding_order_evidence(self):
        offline = PartnerResolver({}, None)
        self.assertEqual(offline.resolve("其他品牌", "采购", explicit="新工作室"), "新工作室")
        with self.assertRaisesRegex(ValueError, "关联档案"):
            offline.resolve("其他品牌", "采购")
        r = self.resolver()
        self.assertEqual(r.resolve("绘本社", "采购", "春日", explicit=link("p"), order_ids=link("o1")), "样例工作室")
        with self.assertRaisesRegex(ValueError, "不符"):
            r.resolve("绘本社", "采购", explicit="新工作室", order_ids=["o1"])
        with self.assertRaisesRegex(ValueError, "品牌档案名称不符"):
            r.resolve("填错的品牌", "采购", explicit="新工作室", brand_record_id="b")
        with self.assertRaisesRegex(ValueError, "未关联"):
            r.resolve("绘本社", "采购", order_ids=["foreign"])
        with self.assertRaisesRegex(ValueError, "模式"):
            r.resolve("绘本社", "采购", order_ids=["o3"])
        with self.assertRaisesRegex(ValueError, "商品或规格"):
            r.resolve("绘本社", "采购", "不相干品名", order_ids=["o1"])

    def test_missing_old_or_broken_links_do_not_guess(self):
        r = self.resolver()
        self.brands[0]["进货单"] = []
        self.brands[0]["迁移来源档案"] = link("p")
        with self.assertRaisesRegex(ValueError, "暂无关联"):
            r.resolve("绘本社", "采购")
        self.brands[0]["进货单"] = link("o1")
        self.orders[0]["供货方（原档案）"] = self.orders[0].pop("供货方")
        with self.assertRaisesRegex(ValueError, "缺少实际供货方"):
            r.resolve("绘本社", "采购")
        self.orders[0]["品牌"] = link("foreign")
        with self.assertRaisesRegex(ValueError, "关联缺失或不一致"):
            r.resolve("绘本社", "采购")

    def test_plain_aliases_and_linked_confirmation(self):
        r = self.resolver()
        self.assertEqual(partner_input({"品牌": "甲", "联系人": "某老师", "收款账户名": "某姓名"}), None)
        self.assertEqual(partner_input({"合作方": "甲", "供货商": ["甲"]}), "甲")
        with self.assertRaisesRegex(ValueError, "多个合作方"):
            partner_input({"合作方": "甲", "供货方": "乙"})
        mixed = partner_input({"供货方": link("p"), "合作方": "另一家工作室"})
        with self.assertRaisesRegex(ValueError, "档案不符"):
            r.resolve("绘本社", "采购", explicit=mixed)

    def test_reverse_requires_supplier_mode_exact_sku_and_brand_backlink(self):
        self.brands.append({"record_id": "b2", "品牌名称": "木工作坊", "进货单": link("o4", "o5")})
        item = {"record_id": "o4", "品牌": link("b2"), "供货方": link("p"),
                "合作模式": ["采购"], "SKU-品名": "书架"}
        self.orders.extend([item, {**item, "record_id": "o5", "SKU-品名": "春日"}])
        r = self.resolver()
        self.assertEqual(r.brand_for_partner("样例工作室", "采购", "书架"), "木工作坊")
        with self.assertRaisesRegex(ValueError, "唯一确定品牌"):
            r.brand_for_partner("样例工作室", "采购", "春日")
        self.assertEqual(r.brand_for_partner(link("p"), "采购", "春日", order_ids=["o1"]), "绘本社")
        with self.assertRaisesRegex(ValueError, "合作方或合作模式"):
            r.brand_for_partner("另一家工作室", "采购", "书架", order_ids=["o4"])
        with self.assertRaisesRegex(ValueError, "唯一确定品牌"):
            r.brand_for_partner("样例工作室", "采购", "从未出现的新品")
        self.brands[1]["进货单"] = []
        with self.assertRaisesRegex(ValueError, "反向关联"):
            r.brand_for_partner("样例工作室", "采购", "书架")

    def test_duplicate_partner_name_does_not_unify_archive_ids(self):
        self.partners.append({"record_id": "twin", "合作方名称": "样例工作室"})
        r = self.resolver()
        with self.assertRaisesRegex(ValueError, "同名"):
            r.matches_partner(self.orders[0], "样例工作室")
        with self.assertRaisesRegex(ValueError, "唯一对应供货方档案"):
            r.brand_for_partner("样例工作室", "采购", "春日")

    def test_project_only_required_fields_and_cache_pulls(self):
        calls = []
        def pull(cfg, base, table, *, field_ids):
            calls.append((base, table, field_ids))
            return {"brand": self.brands, "order": self.orders, "partner": self.partners}[table]
        cfg = {"intent": {"base_token": "test", "brand_table_id": "brand", "history_table_id": "order",
                          "partner_table_id": "partner"}}
        r = PartnerResolver(cfg, pull)
        for _ in range(2):
            self.assertEqual(r.resolve("绘本社", "采购", "春日"), "样例工作室")
        self.assertEqual([c[1] for c in calls], ["brand", "order", "partner"])
        self.assertEqual(calls[-1][2], ("合作方名称",))
