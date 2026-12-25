"""yf-ppt v4.10.0 单测：零黑闪纯淡入淡出（thruBlk=0）、平滑↔淡入淡出呼吸编舞、透明溶图引擎与展陈三配方。"""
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
import ink_blend as ib
import scene_recipes as sr
import verify_first_draft as vfd


class V410InkBlendAndMorphFadeRhythmTests(unittest.TestCase):
    def test_pure_stdlib_python_s_imports_for_v410_modules(self) -> None:
        code = (
            f"import sys; sys.path.insert(0, {str(SCRIPTS)!r}); "
            "import ink_blend, _motion_rules, _recipes_v410, scene_recipes; "
            "print(len(ink_blend.BLEND_MODES), len(_recipes_v410.V410_RECIPE_CATALOG), "
            "len(scene_recipes.RECIPE_CATALOG), callable(_motion_rules.plan_morph_fade_rhythm))"
        )
        proc = subprocess.run([sys.executable, "-S", "-c", code], capture_output=True, text=True, check=True)
        parts = proc.stdout.strip().split()
        self.assertGreaterEqual(int(parts[0]), 5)
        self.assertEqual(parts[1], "3")
        self.assertGreaterEqual(int(parts[2]), 19)
        self.assertEqual(parts[3], "True")

    def test_fade_transition_emits_thrublk_zero_and_cinematic_pacing(self) -> None:
        prs = Presentation()
        s1 = prs.slides.add_slide(prs.slide_layouts[6])
        s2 = prs.slides.add_slide(prs.slide_layouts[6])
        applied_fade = sme._apply_slide_transition(s1, "fade", sme._MOTION_DEFAULTS["cinematic"]["fade"])
        applied_morph = sme._apply_slide_transition(s2, "morph", sme._MOTION_DEFAULTS["cinematic"]["morph"])
        self.assertEqual(applied_fade, "fade")
        self.assertEqual(applied_morph, "morph")
        self.assertGreaterEqual(sme._MOTION_DEFAULTS["cinematic"]["fade"], 600)
        self.assertGreaterEqual(sme._MOTION_DEFAULTS["refined"]["fade"], 450)

        fade_el = s1._element.find("p:transition/p:fade", mr.NS)
        self.assertIsNotNone(fade_el)
        self.assertEqual(fade_el.get("thruBlk"), "0")

        fb_fade = s2._element.find("mc:AlternateContent/mc:Fallback/p:transition/p:fade", mr.NS)
        self.assertIsNotNone(fb_fade)
        self.assertEqual(fb_fade.get("thruBlk"), "0")

        # 零黑闪纯光学交叉淡化（crossfade）：使用 p159:morph + cSld name="yf-crossfade" + thruBlk="0" 回退
        s3 = prs.slides.add_slide(prs.slide_layouts[6])
        applied_cf = sme._apply_slide_transition(s3, "crossfade", 680)
        self.assertEqual(applied_cf, "fade")
        self.assertEqual(mr._detect_transition(s3._element), "fade")
        self.assertIsNotNone(s3._element.find("mc:AlternateContent/mc:Choice/p:transition/p159:morph", mr.NS))
        cf_fb = s3._element.find("mc:AlternateContent/mc:Fallback/p:transition/p:fade", mr.NS)
        self.assertIsNotNone(cf_fb)
        self.assertEqual(cf_fb.get("thruBlk"), "0")

    def test_deck_shell_js_supports_live_data_pptx_rot_and_fade_pacing(self) -> None:
        js_txt = (REPO / "engine" / "assets" / "deck_shell.js").read_text(encoding="utf-8")
        self.assertIn("syncLivePptxRotations", js_txt)
        self.assertIn("data-pptx-rot", js_txt)
        self.assertIn("fade: 640", js_txt)
        self.assertIn("fade: 480", js_txt)

    def test_plan_morph_fade_rhythm_inserts_breaths_and_respects_explicit(self) -> None:
        slides = [
            {"role": "cover", "bg": "#EFE8D6", "is_dark": False},
            {"role": "gallery", "bg": "#EFE8D6", "is_dark": False},
            {"role": "data", "bg": "#EFE8D6", "is_dark": False},
            {"role": "detail", "bg": "#161A1D", "is_dark": True, "transition": "morph"},
            {"role": "nocturnal", "bg": "#161A1D", "is_dark": True},
            {"role": "manifesto", "bg": "#F4F0E4", "is_dark": False},
            {"role": "comparison", "bg": "#F4F0E5", "is_dark": False},
            {"role": "finale", "bg": "#F5F1E6", "is_dark": False},
        ]
        plan = mr.plan_morph_fade_rhythm(slides, motion="cinematic")
        kinds = [p["transition"] for p in plan]
        self.assertEqual(kinds[0], "none")
        self.assertEqual(kinds[1], "morph")
        self.assertEqual(kinds[2], "morph")
        self.assertEqual(kinds[3], "morph")  # 显式 morph 被尊重
        self.assertEqual(kinds[4], "morph")
        self.assertEqual(kinds[5], "fade")   # 破暗回明极性反转 + manifesto 自动插入淡入淡出呼吸
        self.assertEqual(kinds[6], "morph")
        self.assertEqual(kinds[7], "fade")   # 合卷收官自动插入淡入淡出呼吸
        self.assertEqual(plan[5]["transition_dur"], 680)
        self.assertEqual(plan[7]["transition_dur"], 760)

        # _motion_review 识别淡化呼吸停顿与连续过长平滑提示
        flags: list[tuple[str, str]] = []
        pairs_all_morph = [
            {"from": i, "to": i + 1, "transition": "morph", "focus": None, "movement": [],
             "moving_pictures": [], "turns": [], "polarity_change": False, "duration_ms": 1000}
            for i in range(1, 7)
        ]
        rev_all = mr._motion_review(pairs_all_morph, lambda c, m: flags.append((c, m)))
        self.assertEqual(rev_all["longest_morph_run"], 6)
        self.assertEqual(rev_all["fade_breath_pages"], [])
        self.assertTrue(any("淡入淡出呼吸停顿" in msg for msg in rev_all["advice"]))

        pairs_mixed = list(pairs_all_morph)
        pairs_mixed[3] = dict(pairs_mixed[3], transition="fade")
        rev_mix = mr._motion_review(pairs_mixed, lambda c, m: flags.append((c, m)))
        self.assertEqual(rev_mix["fade_breath_pages"], [5])
        self.assertEqual(rev_mix["longest_morph_run"], 3)
        self.assertFalse(any("淡入淡出呼吸停顿" in msg for msg in rev_mix["advice"]))

    def test_verify_first_draft_allows_breath_fade_in_morph_deck(self) -> None:
        prs = Presentation()
        prs.slide_width = Inches(13.333)
        prs.slide_height = Inches(7.5)
        coords = [(1.0, 1.5), (3.6, 1.5), (6.0, 1.8), (6.0, 1.8)]
        trans = ["none", "morph", "fade", "morph"]
        for idx, ((x, y), tr) in enumerate(zip(coords, trans), start=1):
            sl = prs.slides.add_slide(prs.slide_layouts[6])
            tb = sl.shapes.add_textbox(Inches(0.8), Inches(0.6), Inches(9.0), Inches(1.2))
            p = tb.text_frame.paragraphs[0]
            r = p.add_run()
            r.text = f"测试展陈页 {idx} 标题内容清晰可读"
            r.font.size = Pt(28)
            box = sl.shapes.add_shape(1, Inches(x), Inches(y), Inches(2.2), Inches(2.2))
            box.name = "!!hero-card"
            if tr != "none":
                sme._apply_slide_transition(sl, tr, 680 if tr == "fade" else 1000)

        with tempfile.TemporaryDirectory() as tmp:
            pptx_p = Path(tmp) / "breath.pptx"
            prs.save(pptx_p)
            rep = vfd.audit(pptx_p, strict_aesthetic=False)
            self.assertFalse(any("缺少原生对象平滑转换" in e for e in rep["errors"]), rep["errors"])
            self.assertIn("fade", rep["quality"]["transition_types"])
            self.assertIn("morph", rep["quality"]["transition_types"])
            self.assertEqual(rep["quality"]["motion_review"]["fade_breath_pages"], [3])

    def test_ink_blend_all_five_modes_zero_edge_seam(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            td = Path(tmp)
            # 1) 构造宣纸浅底 + 墨色山形 + 朱砂印测试图
            light_src = td / "ink.jpg"
            im_l = Image.new("RGB", (240, 240), (242, 237, 224))
            dr = ImageDraw.Draw(im_l)
            dr.polygon([(50, 190), (120, 60), (190, 190)], fill=(36, 34, 32))
            dr.rectangle([150, 150, 175, 175], fill=(172, 46, 36))
            im_l.save(light_src, "JPEG", quality=95)

            out_paper = td / "ink_rgba.png"
            r1 = ib.blend_paper_strip(light_src, out_paper, pad_l=32, pad_r=32, pad_t=32, pad_b=32)
            self.assertTrue(r1["ok"])
            self.assertTrue(all(v <= 4 for v in r1["edge_alpha_max"].values()), r1["edge_alpha_max"])
            with Image.open(out_paper) as res_img:
                # 山体中心必须保持不透明，角落纸底透明
                self.assertGreater(res_img.getpixel((120, 140))[3], 180)
                self.assertEqual(res_img.getpixel((2, 2))[3], 0)

            # 2) 暗夜深底羽化
            dark_src = td / "night.jpg"
            im_d = Image.new("RGB", (240, 240), (12, 14, 18))
            dr_d = ImageDraw.Draw(im_d)
            dr_d.ellipse([70, 70, 170, 170], fill=(212, 175, 114))
            im_d.save(dark_src, "JPEG", quality=95)

            out_dark = td / "night_rgba.png"
            r2 = ib.blend_dark_feather(dark_src, out_dark, pad_l=36, pad_r=36, pad_t=48, pad_b=32)
            self.assertTrue(r2["ok"])
            self.assertTrue(all(v <= 4 for v in r2["edge_alpha_max"].values()), r2["edge_alpha_max"])

            # 3) 通用柔边
            out_edge = td / "edge_rgba.png"
            r3 = ib.blend_edge_feather(dark_src, out_edge, pad_l=30, pad_r=30, pad_t=30, pad_b=30, elliptical=True)
            self.assertTrue(r3["ok"])
            self.assertEqual(r3["edge_alpha_max"]["top"], 0)

            # 4) 程序化羽化月晕与缺口天仪金环
            out_halo = td / "halo.png"
            r4 = ib.generate_soft_halo(out_halo, size=180)
            self.assertTrue(r4["ok"])
            self.assertEqual(r4["edge_alpha_max"]["top"], 0)
            with Image.open(out_halo) as halo_img:
                self.assertGreater(halo_img.getpixel((90, 90))[3], 200)

            out_ring = td / "ring.png"
            r5 = ib.generate_celestial_ring(out_ring, size=200)
            self.assertTrue(r5["ok"])
            self.assertEqual(r5["edge_alpha_max"]["top"], 0)
            with Image.open(out_ring) as ring_img:
                self.assertEqual(ring_img.size, (200, 200))

    def test_v410_museum_recipes_scaffold_and_entry_budget(self) -> None:
        self.assertGreaterEqual(len(sr.RECIPE_CATALOG), 19)
        for name in ("ink-vertical-cover", "tri-screen-gallery", "moon-gate-medallion"):
            self.assertIn(name, sr.RECIPE_CATALOG)

        with tempfile.TemporaryDirectory() as tmp:
            deck_dir = Path(tmp) / "museum-deck"
            plan = {
                "title": "山水入城",
                "subtitle": "东方留白与城景",
                "palette": "xuan-paper",
                "motion": "cinematic",
                "slides": [
                    {"recipe": "ink-vertical-cover", "title": "山水入城", "palette": "xuan-paper"},
                    {"recipe": "tri-screen-gallery", "title": "宋式三联屏", "palette": "xuan-paper"},
                    {"recipe": "data-focus", "title": "留白量化实证", "palette": "xuan-paper"},
                    {"recipe": "moon-gate-medallion", "title": "粉墙为纸，竹影作画", "palette": "cinema-dusk", "transition": "morph"},
                    {"recipe": "asym-compare", "title": "破暗回明对照", "palette": "xuan-paper"},
                    {"recipe": "finale-fade", "title": "合卷定案", "palette": "xuan-paper"},
                ],
            }
            summary = sr.scaffold_deck(deck_dir, plan, overwrite=True)
            self.assertTrue(summary["ok"])
            self.assertEqual(summary["slides"], 6)
            rhythm = summary["transition_rhythm"]
            self.assertEqual(rhythm[0], "none")
            self.assertEqual(rhythm[1], "morph")
            self.assertEqual(rhythm[3], "morph")  # 显式 morph 生效
            self.assertEqual(rhythm[4], "fade")   # 深→浅极性反转自动穿插淡入淡出呼吸
            self.assertEqual(rhythm[5], "fade")   # 收官页自动淡入淡出呼吸

            s01 = (deck_dir / "web" / "slides" / "s01.html").read_text(encoding="utf-8")
            s02 = (deck_dir / "web" / "slides" / "s02.html").read_text(encoding="utf-8")
            s04 = (deck_dir / "web" / "slides" / "s04.html").read_text(encoding="utf-8")
            s05 = (deck_dir / "web" / "slides" / "s05.html").read_text(encoding="utf-8")
            self.assertIn('data-morph-id="art-hero"', s01)
            self.assertIn('data-morph-id="art-hero"', s02)
            self.assertIn('data-pptx-rot="75"', s04)
            self.assertIn('"transition": "fade"', s05)

        # 首稿入口预算与 v4.10.0 版本红线校验
        entry_bytes = (REPO / "SKILL.md").stat().st_size + (REPO / "references" / "first-draft.md").stat().st_size
        self.assertLessEqual(entry_bytes, 5800, f"首稿入口超限: {entry_bytes} > 5800")
        pkg = json.loads((REPO / "package.json").read_text(encoding="utf-8"))
        parts_v = [int(x) for x in str(pkg["version"]).split(".")[:2]]
        self.assertGreaterEqual(tuple(parts_v), (4, 10))


if __name__ == "__main__":
    unittest.main()
