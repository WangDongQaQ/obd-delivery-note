import contextlib
import io
import json
import sys
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace

from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
import intent


class MissingPriceTest(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        self.input = self.root / "补货.json"
        self.args = SimpleNamespace(partner="示例合作方", input=str(self.input), outdir=self.root / "out",
                                    base="base", dry_run=False, allow_missing_price=False)
        self.common = {"品牌": "甲", "合作模式": "采购", "数量": 3}
        self.items = [dict(self.common, 商品="书签"), dict(self.common, 商品="水杯", 新品="是"),
                      dict(self.common, 商品="笔架")]
        self.history = [{"供货方": "示例合作方", "品牌": "甲", "合作模式": "采购", "SKU-品名": "书签",
                         "record_id": "recA", "单据日期": "2026-10-15", "进货价": 2.75}]

    def generate(self, fetch=None):
        self.input.write_text(json.dumps(self.items, ensure_ascii=False), encoding="utf-8")
        log = io.StringIO()
        with contextlib.redirect_stdout(log):
            intent.run({}, self.args, fetch or (lambda *args: self.history), str)
        return log.getvalue()

    def open_order(self):
        book = load_workbook(next(self.args.outdir.rglob("*.xlsx")))
        self.addCleanup(book.close)
        return book.active

    def test_lists_all_missing_prices_and_other_errors_before_export(self):
        self.items.append(dict(self.common, 商品="便笺", 数量="待定"))
        with self.assertRaises(ValueError) as err:
            self.generate()
        msg = str(err.exception)
        for expected in ("水杯", "本次标注新品", "笔架", "历史进货价缺失", "便笺", "确认本次留空"):
            self.assertIn(expected, msg)
        self.assertFalse(self.args.outdir.exists())

    def test_confirmed_blanks_and_partial_total_are_distinguishable(self):
        self.args.allow_missing_price = True
        log = self.generate()
        for name in ("水杯", "笔架"):
            self.assertIn(name, log)
        ws = self.open_order()
        self.assertEqual((ws["C3"].value, ws["F3"].value), (2.75, 8.25))
        for n in (4, 5):
            self.assertEqual((ws[f"C{n}"].value, ws[f"F{n}"].value), (None, None))
            self.assertIn("已确认留空", ws[f"G{n}"].value)
        self.assertIn("新品", ws["G4"].value)
        self.assertNotIn("新品", ws["G5"].value)
        self.assertEqual((ws["E6"].value, ws["F6"].value), (9, None))
        self.assertIn("已知金额小计 8.25 元", ws["G6"].value)
        self.args.dry_run = True
        preview = self.generate()
        self.assertIn("水杯 | — | — | — | 3 | —", preview)
        self.assertIn("整单预计金额留空", preview)

    def test_new_items_only_work_offline_and_all_blank_does_not_total_zero(self):
        self.items = [self.items[1]]
        self.args.base = None
        no_fetch = lambda *args: self.fail("明确为新品不需要查历史")
        with self.assertRaisesRegex(ValueError, "水杯.*新品"):
            self.generate(no_fetch)
        self.args.allow_missing_price = True
        self.generate(no_fetch)
        ws = self.open_order()
        self.assertIsNone(ws["F4"].value)
        self.assertNotIn("0.00", ws["G4"].value)

    def test_allow_blank_never_bypasses_invalid_or_conflicting_price(self):
        self.args.allow_missing_price = True
        self.items = [self.items[0]]
        self.history.append(dict(self.history[0], 进货价=32, record_id="recB"))
        with self.assertRaisesRegex(ValueError, "同日历史进货价有多个值"):
            self.generate()
        self.history = [dict(self.history[0], 进货价=0)]
        with self.assertRaisesRegex(ValueError, "进价为零"):
            self.generate()
        self.assertFalse(self.args.outdir.exists())

    def test_unavailable_history_can_be_left_blank_only_after_confirmation(self):
        def unavailable(*args):
            raise RuntimeError("连接失败")
        for base, reason in ((None, "未配置"), ("base", "连接失败")):
            self.args.base = base
            self.args.allow_missing_price = False
            with self.subTest(base=base), self.assertRaises(ValueError) as err:
                self.generate(unavailable)
            self.assertIn("历史进货单查询未完成", str(err.exception))
            self.assertIn(reason, str(err.exception))
            self.assertIn("历史价未能核实", str(err.exception))
            self.assertIn("书签", str(err.exception))
        self.args.allow_missing_price = True
        self.generate(unavailable)
        ws = self.open_order()
        self.assertIn("历史价未能核实", ws["G3"].value)
        self.assertNotIn("历史进货价缺失", ws["G3"].value)
        self.assertNotIn("新品", ws["G3"].value)
        self.assertIsNone(ws["C3"].value)

    def test_missing_cli_lists_price_and_honors_batch_confirmation(self):
        from delivery_note import pull_base_records
        self.items = [self.items[0]]
        def fetch(cfg, *args):
            return pull_base_records({"lark_cli": str(self.root / "absent-lark-cli")}, *args)
        with self.assertRaisesRegex(ValueError, "历史价未能核实"):
            self.generate(fetch)
        self.args.allow_missing_price = True
        self.generate(fetch)
        self.assertIsNone(self.open_order()["C3"].value)

    def test_corrupt_history_and_unavailable_demand_are_not_blankable(self):
        self.args.allow_missing_price = True
        def corrupt(*args):
            raise ValueError("导出行数不一致")
        with self.assertRaisesRegex(ValueError, "导出行数不一致"):
            self.generate(corrupt)
        self.args.input = None
        self.args.table_id = "tblDemand"
        def failed(*args):
            raise RuntimeError("需求表无法读取")
        with self.assertRaisesRegex(RuntimeError, "需求表无法读取"):
            self.generate(failed)
        self.assertFalse(self.args.outdir.exists())

    def test_new_item_with_a_known_or_zero_price_keeps_it(self):
        self.items = [dict(self.items[1], 进货价=4), dict(self.common, 商品="赠品", 新品=True, 进货价=0)]
        log = self.generate(lambda *args: self.fail("本次单价已知"))
        self.assertIn("本次有明确价格的新品", log)
        self.assertIn("水杯（采购，进货价 4.00 元）", log)
        ws = self.open_order()
        self.assertEqual((ws["C3"].value, ws["C4"].value, ws["F5"].value), (4, 0, 12))
        self.assertIn("新品", ws["G3"].value)

    def test_ambiguous_variant_is_not_treated_as_new_or_blankable(self):
        self.args.allow_missing_price = True
        self.items = [self.items[0]]
        self.history = [dict(self.history[0], 颜色="红"), dict(self.history[0], 颜色="蓝", 进货价=9)]
        with self.assertRaisesRegex(ValueError, "请核实颜色"):
            self.generate()

    def test_multiple_named_variants_are_not_blankable(self):
        self.args.allow_missing_price = True
        self.items = [self.items[0]]
        self.history = [dict(self.history[0], **{"SKU-品名": name}) for name in ("书签-红", "书签-蓝")]
        with self.assertRaisesRegex(ValueError, "多个可能的款式"):
            self.generate()


if __name__ == "__main__":
    unittest.main()
