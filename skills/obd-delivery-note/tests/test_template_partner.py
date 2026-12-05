"""Validate the distributable templates and their PNG header layouts."""
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import patch

from openpyxl import load_workbook
from PIL import ImageDraw

SKILL = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(SKILL / "scripts"))
from preview import render


class PartnerHeaderTest(unittest.TestCase):
    def test_both_templates_have_separate_brand_and_partner(self):
        for mode in ("采购", "寄售"):
            with self.subTest(mode=mode):
                path = SKILL / "assets/templates" / f"onbaordingland_{mode}进货单模板.xlsx"
                book = load_workbook(path)
                self.addCleanup(book.close)
                sheet = book.active
                self.assertEqual([c.value for c in sheet[2][:4]], ["品牌", None, "合作方", None])
                self.assertIn("D2:F2", sheet.merged_cells)
                self.assertEqual(sheet["D3"].value, mode)
                self.assertTrue(all(cell.value is None for row in sheet.iter_rows(min_row=5, max_row=9) for cell in row))

    def test_preview_respects_new_and_old_header_merges(self):
        path = SKILL / "assets/templates" / "onbaordingland_采购进货单模板.xlsx"
        for legacy in (False, True):
            with self.subTest(legacy=legacy), tempfile.TemporaryDirectory() as tmp:
                source = Path(tmp) / "fixture.xlsx"
                book = load_workbook(path)
                sheet = book.active
                sheet["B2"] = "示例品牌"
                if legacy:
                    sheet.unmerge_cells("D2:F2")
                    sheet.merge_cells("B2:F2")
                else:
                    sheet["D2"] = "示例工作室"
                book.save(source)
                book.close()
                labels = {}
                draw_text = ImageDraw.ImageDraw.text

                def capture(canvas, xy, text, *args, **kwargs):
                    labels[text] = xy[0]
                    return draw_text(canvas, xy, text, *args, **kwargs)

                with patch.object(ImageDraw.ImageDraw, "text", capture):
                    render(source, Path(tmp) / "preview.png")
                self.assertLess(labels["品牌"], labels["示例品牌"])
                if legacy:
                    self.assertNotIn("合作方", labels)
                else:
                    self.assertLess(labels["示例品牌"], labels["合作方"])
                    self.assertLess(labels["合作方"], labels["示例工作室"])
