import contextlib
import io
import sys
import unittest
from pathlib import Path
from unittest.mock import patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
import delivery_note as cli


class PlanSourceTest(unittest.TestCase):
    def invoke(self, flags, expected_table=None, expected_view=None):
        calls = []
        cfg = {"intent": {"base_token": "historyBase", "plan_table_id": "tblObsolete"}}

        def read(config, base, table, view=None):
            calls.append((base, table, view))
            return [{"供货方": "合作方甲", "record_id": "recSeed", "品牌": "甲", "商品": "杯", "数量": 1,
                     "进货价": 10, "合作模式": "采购"}]

        with patch.object(cli, "load_config", return_value=cfg), patch.object(cli, "pull_base_records", side_effect=read), \
             patch.object(cli, "run_lark", return_value={"data": {"obj_type": "bitable", "obj_token": "demandBase"}}), \
             contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
            if expected_table:
                cli.main(["plan", "--dry-run", *flags])
            else:
                with self.assertRaises(SystemExit):
                    cli.main(["plan", "--dry-run", *flags])
        expected_calls = [("demandBase", expected_table, expected_view)] if expected_table else []
        self.assertEqual(calls, expected_calls)

    def test_legacy_demand_default_is_ignored(self):
        self.invoke([])
        self.invoke(["--base", "demandBase"])

    def test_selected_table_and_view_reach_feishu(self):
        for option in ("--input", "--base"):
            for kind in ("wiki", "base"):
                with self.subTest(option=option, kind=kind):
                    self.invoke([option, f"https://example.feishu.cn/{kind}/demandBase?table=tblThisOrder&view=vewThisMonth"],
                                "tblThisOrder", "vewThisMonth")
        self.invoke(["--base", "demandBase", "--table-id", "tblOther"], "tblOther")

    def test_external_demand_base_is_separate_from_price_history(self):
        calls = []
        cfg = {"intent": {"base_token": "historyBase", "history_table_id": "tblPrice"}}

        def read(config, base, table, view=None):
            calls.append((base, table, view))
            if table == "tblPrice":
                return [{"供货方": "合作方甲", "record_id": "recPrice", "品牌": "甲", "SKU-品名": "杯", "合作模式": "采购",
                         "单据日期": "2026-11-30", "进货价": 10}]
            return [{"供货方": "合作方甲", "record_id": "recDemand", "品牌": "甲", "商品名": "杯", "数量": 2, "合作模式": "采购"}]

        with patch.object(cli, "load_config", return_value=cfg), patch.object(cli, "pull_base_records", side_effect=read), \
             contextlib.redirect_stdout(io.StringIO()):
            cli.main(["plan", "--dry-run", "--input", "https://example.feishu.cn/base/demandBase?table=tblA&view=vewA"])
        self.assertEqual(calls, [("demandBase", "tblA", "vewA"), ("historyBase", "tblPrice", None)])

    def test_conflicting_source_is_rejected(self):
        self.invoke(["--input", "https://example.feishu.cn/base/A?table=tblX", "--table-id", "tblY"])
        self.invoke(["--input", "https://example.feishu.cn/base/A?view=vewOrphan"])
        self.invoke(["--input", "https://example.feishu.cn/base/A?table=tblA&table=tblB"])
        self.invoke(["--input", "list.csv", "--table-id", "tblY"])
