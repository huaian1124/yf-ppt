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
from pptx.dml.color import RGBColor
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
    def test_native_turn_library(self):
        from motion_kit import apply_deck_motion_layers
        from motion_kit.turns import TURNS, choose_turn
        self.assertEqual(choose_turn("detail", ["focus", "ripple"]), "scan")
        for style in TURNS:
            with self.subTest(style=style), TemporaryDirectory() as tmp:
                p = Presentation()
                for i in range(3):
                    s = p.slides.add_slide(p.slide_layouts[6])
                    if i == 1:
                        s._element.set("show", "0")
                layer = dict(type="page_turn", style=style, text="卷首", box=[100, 100, 1200, 750])
                meta = dict(slides=[{}, {}, dict(motion_layers=[layer])])
                apply_deck_motion_layers(p, meta, Path(tmp))
                path = Path(tmp)/"pair.pptx"
                p.save(path)
                saved = Presentation(path)
                self.assertEqual(len(saved.slides[1].shapes), 0)
                self.assertEqual([sh.name for sh in saved.slides[0].shapes], [sh.name for sh in saved.slides[2].shapes])
                pair = audit(path)["quality"]["visible_pair_coverage"]["pairs"][0]
                self.assertEqual(pair["turns"], [style])
                self.assertEqual(pair["moving_pictures"], [])
                self.assertEqual(pair["transition"], "morph")

    def test_turn_rejects_bad_input_before_drawing(self):
        from motion_kit.turns import add_turn
        p = Presentation()
        for _ in range(2):
            p.slides.add_slide(p.slide_layouts[6])
        for bad in [{"style":"missing"}, {"style":"type"}, {"box":[0,0,9000,300]},
                    {"accent":"xyz"}, {"dur_ms":True}, {"reverse":"yes"}]:
            with self.assertRaises(ValueError):
                add_turn(p, 1, {"style":"gate", **bad})
        self.assertEqual(sum(len(s.shapes) for s in p.slides), 0)

    def test_pace_uses_crop_scale_rotation_and_previous_visible_slide(self):
        from html_to_pptx import _motion_duration
        from morph_geometry import duration
        self.assertLess(duration(.06, 1, 0, 0), duration(.2, 1, 0, 0))
        self.assertLess(duration(.2, 1, 0, 0), duration(.45, 1, 0, 0))
        self.assertLessEqual(duration(12, 100, 180, 1), 1400)
        deck = Presentation()
        buf = BytesIO()
        Image.new("RGB", (160, 90), "seagreen").save(buf, "PNG")
        for i in range(3):
            page = deck.slides.add_slide(deck.slide_layouts[6])
            pic = page.shapes.add_picture(buf, Inches(7 if i == 1 else 1), Inches(1), Inches(2))
            pic.name = "!!同一处"
            if i == 1:
                page._element.set("show", "0")
        self.assertEqual(_motion_duration(deck, page, 900), 900)
        pic.crop_left = .5
        self.assertGreater(_motion_duration(deck, page, 900), 1100)
        pic.crop_left = 0
        pic.rotation = 359
        self.assertLess(_motion_duration(deck, page, 900), 910)
        pic.rotation = 90
        self.assertGreater(_motion_duration(deck, page, 900), 1050)
        pic.rotation = 0
        pic.width *= 2
        self.assertGreater(_motion_duration(deck, page, 900), 1050)

    def test_secondary_jump_and_explicit_time_survive_roundtrip(self):
        from html_to_pptx import _apply_slide_transition
        deck = Presentation()
        for i in range(2):
            page = deck.slides.add_slide(deck.slide_layouts[6])
            page.background.fill.solid()
            page.background.fill.fore_color.rgb = RGBColor.from_string("FFFFFF" if not i else "101010")
            for key, left, w in (("图例", 1 + i * .2, 5), ("题句", 1 + i * 5, 2)):
                box = page.shapes.add_textbox(Inches(left), Inches(1 if w == 5 else 3), Inches(w), Inches(1))
                box.name = "!!" + key
                box.text = key
        _apply_slide_transition(page, "morph", 615)
        with TemporaryDirectory() as tmp:
            path = Path(tmp) / "pace.pptx"
            deck.save(path)
            r = audit(path)
            pair = r["quality"]["visible_pair_coverage"]["pairs"][0]
            self.assertEqual(pair["duration_ms"], 615)
            self.assertEqual(pair["focus"]["name"], "!!图例")
            self.assertTrue(pair["polarity_change"])
            self.assertIn("中心跨幅 50%", r["quality"]["motion_review"]["advice"][0])
            self.assertIn("明暗反转", r["quality"]["motion_review"]["advice"][0])
            self.assertIn("615 ms", r["quality"]["motion_review"]["advice"][0])
            self.assertEqual(audit(path, delivery_mode="template")["quality"]["motion_review"], {})

    def test_fixed_window_does_not_fake_crop_movement(self):
        from verify_first_draft import moves
        deck = Presentation()
        pics = []
        for color in ("olive", "salmon"):
            buf = BytesIO()
            Image.new("RGB", (80, 80), color).save(buf, "PNG")
            page = deck.slides.add_slide(deck.slide_layouts[6])
            pics.append(page.shapes.add_picture(buf, 0, 0, Inches(3)))
        pics[-1].crop_top = .15
        self.assertFalse(moves(*pics, deck.slide_width, deck.slide_height))

    def test_picture_replacement_run_and_native_tempo(self):
        from html_to_pptx import _motion_duration
        with TemporaryDirectory() as tmp:
            deck = Presentation()
            for i in range(4):
                page = deck.slides.add_slide(deck.slide_layouts[6])
                buf = BytesIO()
                Image.new("RGB", (160, 90), (20*i, 10, 0)).save(buf, "PNG")
                pic = page.shapes.add_picture(buf, Inches(.5 + .4*i), Inches(1), Inches(5))
                pic.name = "!!画作"
                if i:
                    transition(page, 720)
                    self.assertLess(_motion_duration(deck, page, 700), 700)
            path = Path(tmp)/"run.pptx"
            deck.save(path)
            result = audit(path)
            self.assertIn("repeated-picture-swap", result["rule_tiers"]["advisory"])
            self.assertEqual(result["quality"]["motion_review"]["longest_picture_swap_run"], 3)
            self.assertEqual(result["quality"]["motion_review"]["picture_motion_pages"], [2, 3, 4])
            self.assertEqual(result["quality"]["motion_review"]["longest_picture_run"], 3)
            self.assertNotIn("repeated-picture-swap", audit(path, delivery_mode="static")["rule_tiers"]["advisory"])
            pic.left = Inches(5)
            self.assertGreater(_motion_duration(deck, page, 700), 700)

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
