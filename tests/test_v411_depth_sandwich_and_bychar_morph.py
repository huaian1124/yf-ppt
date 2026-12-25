"""yf-ppt v4.11.0 单测：原生 morph-char/word 字符飞组、subject-cutout 景深前景抠图与电影三配方。"""
from __future__ import annotations

import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest

REPO = Path(__file__).resolve().parents[1]
SCRIPTS = REPO / "scripts"
ENGINE = REPO / "engine" / "scripts"
for p in (str(SCRIPTS), str(ENGINE)):
    if p not in sys.path:
        sys.path.insert(0, p)

from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.util import Inches, Pt

import _motion_rules as mr
import _slide_motion_emit as sme
import deck_shell as ds
import ink_blend as ib
import scene_recipes as sr
import verify_first_draft as vfd


class V411DepthSandwichAndByCharMorphTests(unittest.TestCase):
    def test_pure_stdlib_python_s_imports_for_v411_modules(self) -> None:
        code = (
            f"import sys; sys.path.insert(0, {str(SCRIPTS)!r}); "
            "import ink_blend, _recipes_v411, scene_recipes, _motion_rules; "
            "print(len(ink_blend.BLEND_MODES), len(_recipes_v411.V411_RECIPE_CATALOG), "
            "len(scene_recipes.RECIPE_CATALOG), 'subject-cutout' in ink_blend.BLEND_MODES)"
        )
        proc = subprocess.run([sys.executable, "-S", "-c", code], capture_output=True, text=True, check=True)
        parts = proc.stdout.strip().split()
        self.assertEqual(parts[0], "6")
        self.assertGreaterEqual(int(parts[1]), 3)
        self.assertGreaterEqual(int(parts[2]), 22)
        self.assertEqual(parts[3], "True")

    def test_morph_char_and_morph_word_ooxml_and_verifier_acceptance(self) -> None:
        prs = Presentation()
        prs.slide_width = Inches(13.333)
        prs.slide_height = Inches(7.5)
        texts = [
            "光影构筑空间秩序",
            "空间秩序 · 源自克制的光",
            "克制之光 · 成就城市地标",
        ]
        trans = ["none", "morph-char", "morph-word"]
        for idx, (txt, tr) in enumerate(zip(texts, trans), start=1):
            sl = prs.slides.add_slide(prs.slide_layouts[6])
            tb = sl.shapes.add_textbox(Inches(1.0), Inches(2.2), Inches(11.0), Inches(1.8))
            tb.name = "!!kinetic-headline"
            r = tb.text_frame.paragraphs[0].add_run()
            r.text = txt
            r.font.size = Pt(44)
            if tr != "none":
                applied = sme._apply_slide_transition(sl, tr, 1100)
                self.assertEqual(applied, tr)

        s2_morph = prs.slides[1]._element.find("mc:AlternateContent/mc:Choice/p:transition/p159:morph", mr.NS)
        s3_morph = prs.slides[2]._element.find("mc:AlternateContent/mc:Choice/p:transition/p159:morph", mr.NS)
        self.assertIsNotNone(s2_morph)
        self.assertEqual(s2_morph.get("option"), "byChar")
        self.assertIsNotNone(s3_morph)
        self.assertEqual(s3_morph.get("option"), "byWord")
        self.assertEqual(mr._detect_transition(prs.slides[1]._element), "morph-char")
        self.assertEqual(mr._detect_transition(prs.slides[2]._element), "morph-word")

        with tempfile.TemporaryDirectory() as tmp:
            p = Path(tmp) / "bychar.pptx"
            prs.save(p)
            rep = vfd.audit(p, strict_aesthetic=False)
            self.assertFalse(any("缺少原生对象平滑转换" in e for e in rep["errors"]), rep["errors"])
            self.assertIn("morph-char", rep["quality"]["transition_types"])
            self.assertIn("morph-word", rep["quality"]["transition_types"])
            self.assertEqual(rep["quality"]["motion_review"]["char_morph_pages"], [2, 3])

    def test_deck_shell_emits_morph_char_attr_and_js_char_flip(self) -> None:
        html_out = ds.assemble_deck_html(
            slides=[
                {"slide_number": 1, "html": '<h1 data-morph-id="k">光筑未来</h1>', "bg": "#141414", "transition": "none"},
                {"slide_number": 2, "html": '<h1 data-morph-id="k">未来光筑</h1>', "bg": "#141414", "transition": "morph-char"},
            ],
            title="字符飞组测试",
            theme={"palette": "matte-graphite", "motion": "cinematic"},
        )
        self.assertIn('data-transition="morph-char"', html_out)
        self.assertIn("animateCharMorphPair", html_out)

    def test_subject_cutout_extracts_lower_center_monolith_cleanly(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            td = Path(tmp)
            src = td / "monolith.jpg"
            im = Image.new("RGB", (320, 180), (20, 20, 22))
            dr = ImageDraw.Draw(im)
            # 模拟中下部带暖金轮廓光的建筑塔体
            dr.polygon([(110, 179), (150, 62), (170, 62), (210, 179)], fill=(96, 86, 72))
            dr.line([(150, 62), (170, 62)], fill=(212, 175, 114), width=3)
            im.save(src, "JPEG", quality=95)

            dst = td / "monolith_fg.png"
            res = ib.extract_subject_cutout(src, dst, top_clear_ratio=0.22, pad_l=24, pad_r=24, pad_b=10)
            self.assertTrue(res["ok"])
            self.assertEqual(res["mode"], "subject-cutout")
            self.assertGreater(res["fg_coverage_ratio"], 0.08)
            self.assertEqual(res["edge_alpha_max"]["top"], 0)
            with Image.open(dst) as fg:
                # 顶部天幕必须完全透明，建筑主体核心不透明
                self.assertEqual(fg.getpixel((160, 18))[3], 0)
                self.assertGreater(fg.getpixel((160, 120))[3], 200)

    def test_v411_three_cinematic_recipes_scaffold_and_budget(self) -> None:
        self.assertGreaterEqual(len(sr.RECIPE_CATALOG), 22)
        for name in ("depth-sandwich-hero", "kinetic-type-manifesto", "cinematic-split-lens"):
            self.assertIn(name, sr.RECIPE_CATALOG)

        with tempfile.TemporaryDirectory() as tmp:
            deck_dir = Path(tmp) / "cinema-deck"
            plan = {
                "title": "光筑未来",
                "subtitle": "极简光影与空间秩序",
                "palette": "matte-graphite",
                "motion": "cinematic",
                "slides": [
                    {"recipe": "depth-sandwich-hero", "title": "光筑未来"},
                    {"recipe": "cinematic-split-lens", "title": "光影构筑空间秩序"},
                    {"recipe": "kinetic-type-manifesto", "title": "克制之光", "metric": "32°", "metric_label": "午后黄金入射角"},
                    {"recipe": "finale-fade", "title": "收官定案"},
                ],
            }
            summary = sr.scaffold_deck(deck_dir, plan, overwrite=True)
            self.assertTrue(summary["ok"])
            self.assertEqual(summary["slides"], 4)
            self.assertEqual(summary["transition_rhythm"], ["none", "morph", "morph-char", "fade"])

            s01 = (deck_dir / "web" / "slides" / "s01.html").read_text(encoding="utf-8")
            s02 = (deck_dir / "web" / "slides" / "s02.html").read_text(encoding="utf-8")
            s03 = (deck_dir / "web" / "slides" / "s03.html").read_text(encoding="utf-8")
            self.assertIn('data-morph-id="depth-fg"', s01)
            self.assertIn('data-morph-id="depth-title"', s01)
            self.assertIn('data-morph-id="lens-wide"', s02)
            self.assertIn('"transition": "morph-char"', s03)

        entry_bytes = (REPO / "SKILL.md").stat().st_size + (REPO / "references" / "first-draft.md").stat().st_size
        self.assertLessEqual(entry_bytes, 5800, f"首稿入口超限: {entry_bytes} > 5800")
        pkg = json.loads((REPO / "package.json").read_text(encoding="utf-8"))
        parts_v = [int(x) for x in str(pkg["version"]).split(".")[:2]]
        self.assertGreaterEqual(tuple(parts_v), (4, 11))

    def test_dumbbell_accepts_name_alias_and_renders_endpoint_values(self) -> None:
        import advanced_charts as ac

        svg = ac.render_advanced_chart_svg(
            {
                "id": "db-alias",
                "type": "dumbbell",
                "title": "暗底哑铃图测试",
                "polarity": "dark",
                "items": [{"name": "视觉防眩舒适度", "start": 54, "end": 94, "highlight": True}],
            },
            width=900,
            height=460,
        )
        self.assertIn("视觉防眩舒适度", svg)
        self.assertIn(">54<", svg)
        self.assertIn(">94<", svg)

    def test_bychar_anti_clutter_guardrail_limits_long_sentences_and_overuse(self) -> None:
        # 超过 6 字的长句不会自动触发凌乱的 morph-char，且全稿最多自动触发 1 次
        slides = [
            {"role": "cover", "title": "光筑未来", "bg": "#141414", "is_dark": True},
            {"recipe": "kinetic-type-manifesto", "title": "这是一句超过十个字的非常长宣言标题", "bg": "#141414", "is_dark": True},
            {"recipe": "kinetic-type-manifesto", "title": "克制之光", "bg": "#141414", "is_dark": True},
            {"recipe": "kinetic-type-manifesto", "title": "自然天光", "bg": "#141414", "is_dark": True},
            {"role": "finale", "title": "合卷定案", "bg": "#141414", "is_dark": True},
        ]
        plan = mr.plan_morph_fade_rhythm(slides, motion="cinematic")
        self.assertNotEqual(plan[1]["transition"], "morph-char")  # 长句禁自动飞字
        self.assertEqual(plan[2]["transition"], "morph-char")     # 4 字短题允许第 1 次
        self.assertNotEqual(plan[3]["transition"], "morph-char")  # 第 2 次自动抑制防凌乱


if __name__ == "__main__":
    unittest.main()
