from io import BytesIO
import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest

from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Inches

from tests._inproc import call_main, load_script_module


SCRIPT = Path(__file__).resolve().parents[1] / "scripts" / "inspect_pptx.py"


class InspectPptxTests(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.root = Path(folder.name)

    def inspect(self, deck, baseline=None, *, allow_pages=None, returncode=0):
        argv = [str(deck)]
        if baseline:
            argv.extend(["--baseline", str(baseline)])
        if allow_pages is not None:
            argv.extend(["--allow-pages", *map(str, allow_pages)])
        mod = load_script_module(SCRIPT, "yf_inspect_pptx")
        result = call_main(mod.main, argv)
        self.assertEqual(result.returncode, returncode, result.stderr)
        return json.loads(result.stdout)

    def test_reports_grouped_text_native_objects_and_image_only_page(self):
        deck = Presentation()
        slide = deck.slides.add_slide(deck.slide_layouts[6])
        group = slide.shapes.add_group_shape()
        group.shapes.add_textbox(Inches(1), Inches(1), Inches(3), Inches(1)).text = "可改的标题"
        slide.shapes.add_table(1, 2, Inches(1), Inches(2), Inches(3), Inches(1))
        data = CategoryChartData()
        data.categories = ["A", "B"]
        data.add_series("气温", [17, 25])
        slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1), Inches(3), Inches(3), Inches(2), data)
        slide.notes_slide.notes_text_frame.text = "讲者备注"
        image_page = deck.slides.add_slide(deck.slide_layouts[6])
        picture = BytesIO()
        Image.new("RGB", (40, 30), "teal").save(picture, "PNG")
        image_page.shapes.add_picture(picture, 0, 0, deck.slide_width, deck.slide_height)
        path = self.root / "可编辑检查.pptx"
        deck.save(path)

        original = path.read_bytes()
        report = self.inspect(path)
        self.assertEqual(path.read_bytes(), original)
        self.assertEqual(report["slide_count"], 2)
        first, second = report["slides"]
        self.assertEqual(first["editable_text_shapes"], 1)
        self.assertEqual(first["native_tables"], 1)
        self.assertEqual(first["native_charts"], 1)
        self.assertEqual(first["charts_with_embedded_data"], 1)
        self.assertTrue(first["has_speaker_notes"])
        self.assertTrue(second["picture_only"])

    def test_notes_change_does_not_flag_a_page_linking_to_the_changed_slide(self):
        deck = Presentation()
        first = deck.slides.add_slide(deck.slide_layouts[6])
        second = deck.slides.add_slide(deck.slide_layouts[6])
        shape = first.shapes.add_textbox(Inches(1), Inches(1), Inches(3), Inches(1))
        shape.text = "下一页"
        shape.click_action.target_slide = second
        second.notes_slide.notes_text_frame.text = "原备注"
        baseline = self.root / "原稿.pptx"
        deck.save(baseline)

        revised = Presentation(baseline)
        revised.slides[1].notes_slide.notes_text_frame.text = "修订的备注"
        result = self.root / "改稿.pptx"
        revised.save(result)
        comparison = self.inspect(result, baseline)["comparison"]
        self.assertFalse(comparison["canvas_changed"])
        self.assertEqual([item["slide"] for item in comparison["changed_slides"]], [2])
        self.assertIn("/ppt/notesSlides/notesSlide1.xml", comparison["changed_slides"][0]["parts"])
        allowed = self.inspect(result, baseline, allow_pages=[2])["scope_check"]
        self.assertTrue(allowed["passed"])
        blocked = self.inspect(result, baseline, allow_pages=[1], returncode=1)["scope_check"]
        self.assertFalse(blocked["passed"])
        self.assertEqual(blocked["unexpected_slides"], [2])

    def test_shared_layout_change_only_flags_pages_using_that_layout(self):
        deck = Presentation()
        for index in (6, 6, 5):
            deck.slides.add_slide(deck.slide_layouts[index])
        baseline = self.root / "原稿.pptx"
        deck.save(baseline)

        revised = Presentation(baseline)
        fill = revised.slide_layouts[6].background.fill
        fill.solid()
        fill.fore_color.rgb = RGBColor(28, 65, 102)
        result = self.root / "改稿.pptx"
        revised.save(result)
        changed = self.inspect(result, baseline)["comparison"]["changed_slides"]
        self.assertEqual([item["slide"] for item in changed], [1, 2])

    def test_insertion_removal_and_reordering_cannot_pass_a_local_edit_check(self):
        deck = Presentation()
        for page in ("首页", "内容", "结尾"):
            slide = deck.slides.add_slide(deck.slide_layouts[6])
            slide.shapes.add_textbox(0, 0, Inches(2), Inches(1)).text = page
        baseline = self.root / "原顺序.pptx"
        deck.save(baseline)

        revised = Presentation(baseline)
        added = revised.slides.add_slide(revised.slide_layouts[6])
        added.shapes.add_textbox(0, 0, Inches(2), Inches(1)).text = "新增"
        page_ids = revised.slides._sldIdLst
        removed = page_ids[2]
        revised.part.drop_rel(removed.rId)
        page_ids.remove(removed)
        page_ids.insert(0, page_ids[1])
        result = self.root / "不同顺序.pptx"
        revised.save(result)

        report = self.inspect(result, baseline, allow_pages=[1, 2, 3], returncode=1)
        self.assertEqual(report["comparison"]["added_slides"], [3])
        self.assertEqual(report["comparison"]["removed_slides"], [3])
        self.assertTrue(report["comparison"]["slide_order_changed"])
        self.assertEqual(report["scope_check"]["unexpected_slides"], [])
        self.assertFalse(report["scope_check"]["passed"])


    def test_summary_keeps_failed_scope_and_writes_full_report(self):
        initial = Presentation()
        initial.slides.add_slide(initial.slide_layouts[6])
        initial.slides.add_slide(initial.slide_layouts[6])
        baseline = self.root / "原稿.pptx"
        initial.save(baseline)
        initial.slides[1].notes_slide.notes_text_frame.text = "改动"
        revised = self.root / "改稿.pptx"
        initial.save(revised)
        full = self.inspect(revised, baseline, allow_pages=[1], returncode=1)
        report = self.root / "明细.json"
        run = subprocess.run([sys.executable, "-X", "utf8", str(SCRIPT), str(revised),
                              "--baseline", str(baseline), "--allow-pages", "1",
                              "--summary", "--report", str(report)],
                             capture_output=True, encoding="utf-8", timeout=20)
        self.assertEqual(run.returncode, 1, run.stderr)
        summary = json.loads(run.stdout)
        self.assertEqual(summary["scope_check"], full["scope_check"])
        self.assertEqual(summary["changed_pages"], [2])
        self.assertNotIn("comparison", summary)
        self.assertEqual(json.loads(report.read_text(encoding="utf-8")), full)


if __name__ == "__main__":
    unittest.main()
