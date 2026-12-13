"""用生成和回读的原生对象检验图表与编辑建议。"""
from io import BytesIO
import json
import subprocess
from unittest.mock import patch
from pathlib import Path
import sys
from tempfile import TemporaryDirectory
from unittest import TestCase

from PIL import Image
from pptx import Presentation
from pptx.enum.chart import XL_DATA_LABEL_POSITION as Position
from pptx.util import Inches, Pt

ROOT = Path(__file__).resolve().parents[1]
for path in (ROOT / "scripts", ROOT / "engine" / "scripts"):
    sys.path.insert(0, str(path))
from scripts.build import pptx_chart
from scripts.verify_first_draft import audit
from scripts.aesthetic_audit import audit_render_dir
from scripts.native_motion import transition


class EditorialTests(TestCase):
    def chart(self, kind, series, **options):
        deck = Presentation()
        page = deck.slides.add_slide(deck.slide_layouts[6])
        pptx_chart(page, dict(id="x", type=kind, box=[50, 50, 800, 600],
                              categories=["甲", "乙", "丙"], series=series, **options), 6000, 6000)
        buf = BytesIO()
        deck.save(buf)
        return Presentation(buf).slides[0].shapes[0].chart

    def test_line_series(self):
        a = dict(name="东厅", values=[3, 5, 7])
        b = dict(name="西厅", values=[4, 6, 8])
        for pair in ([a, b], [b, a]):
            series = self.chart("line", pair).series
            self.assertNotEqual(series[0].marker.style, series[1].marker.style)
            self.assertEqual(series[pair.index(a)].data_labels.position, Position.BELOW)
            self.assertEqual(series[pair.index(b)].data_labels.position, Position.ABOVE)
        for values in ([5, 3, 6], [None, 4, 6], [3, 4, 5]):
            chart = self.chart("line", [a, dict(b, values=values)])
            self.assertFalse(chart.series[0]._element.xpath("./c:dLbls"))
        self.assertFalse(self.chart("line", [a, b], data_labels=False).plots[0].has_data_labels)

    def test_partial_highlight(self):
        for kind in ("pie", "doughnut"):
            points = self.chart(kind, [dict(name="席位", values=[3, 5, 7],
                                            point_colors={"1": "#123456"})]).series[0].points
            colors = [str(point.format.fill.fore_color.rgb) for point in points]
            self.assertEqual(colors[1], "123456")
            self.assertEqual(len(set(colors)), 3)

    def test_visible_repetition_and_quote(self):
        with TemporaryDirectory() as tmp:
            deck = Presentation()
            for n in range(4):
                slide = deck.slides.add_slide(deck.slide_layouts[6])
                if n == 1:
                    slide._element.set("show", "0")
                    continue
                for i, text in enumerate(("赋能产业共创新未来" if n == 0 else "“赋能产业共创新未来”",
                                          "访谈原始记录", "来访者的一段说明")):
                    box = slide.shapes.add_textbox(Inches(1 + n * .03), Inches(1+i), Inches(7), Inches(.6))
                    box.text = text
                    box.text_frame.paragraphs[0].runs[0].font.size = Pt(28 if i == 0 else 17)
                    if not i:
                        box.name = "!!标题"
                if n:
                    transition(slide, 760)
            path = Path(tmp) / "draft.pptx"
            deck.save(path)
            result = audit(path, strict_aesthetic=True)
            self.assertTrue(result["ok"], result["errors"])
            self.assertIn("repeated-text-layout", result["rule_tiers"]["advisory"])
            self.assertEqual(sum("泛化表达" in msg for msg in result["warnings"]), 1)
            self.assertTrue(any("P1, P3, P4" in msg for msg in result["warnings"]))
            deck.slides[2].shapes[2].top = Inches(5)
            deck.save(path)
            self.assertNotIn("repeated-text-layout", audit(path)["quality"]["anti_ai_flags"])

    def test_gray_summary_ignores_auxiliary_images_and_reports_empty_directory(self):
        with TemporaryDirectory() as tmp:
            folder = Path(tmp)
            cmd = [sys.executable, str(ROOT / "scripts/aesthetic_audit.py"), tmp, "--compact", "--no-overviews"]
            for name in ("interactive-1120x680.png", "html-s1-bg.png"):
                Image.new("RGB", (80, 45)).save(folder / name)
            empty = subprocess.run(cmd, capture_output=True)
            self.assertEqual(empty.returncode, 2)
            self.assertTrue(json.loads(empty.stdout)["errors"])
            for n in (1, 2):
                Image.new("RGB", (80, 45), "white").save(folder / f"html-s{n}.png")
            with patch.object(Image, "open", wraps=Image.open) as op:
                full = audit_render_dir(folder)
                self.assertEqual(op.call_count, 2)
            slim = json.loads(subprocess.check_output(cmd))
            self.assertEqual(slim["slides"], 2)
            self.assertEqual(full["grayscale_summary"], slim["grayscale_summary"])
            self.assertEqual((len(full["warnings"]), len(slim["warnings"])), (2, 1))
            self.assertIn("2=255–255", slim["warnings"][0])

    def test_overview_order(self):
        with TemporaryDirectory() as tmp:
            for n in (1, 10, 2):
                Image.new("RGB", (64, 36)).save(Path(tmp) / f"s{n}.png")
            pages = audit_render_dir(Path(tmp), write_overviews=False)["pages"]
            self.assertEqual([p["file"] for p in pages], ["s1.png", "s2.png", "s10.png"])
