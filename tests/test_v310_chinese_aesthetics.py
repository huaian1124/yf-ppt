"""yf-PPT v3.1.0 中国高审美氛围色板、矢量裁切、纯 Morph 空间运镜与 7 大审美防线单测。"""
from __future__ import annotations

from io import BytesIO
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
import unittest

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE
from pptx.util import Emu, Pt

REPO = Path(__file__).resolve().parents[1]
SCRIPTS = REPO / "scripts"
ENGINE = REPO / "engine" / "scripts"
for _p in (SCRIPTS, ENGINE):
    if str(_p) not in sys.path:
        sys.path.insert(0, str(_p))

import aesthetic_audit
import deck_rhythm
import deck_shell
import html_to_pptx
from motion_kit import palette
import verify_first_draft
import visual_framing


def _save_solid_png(path: Path, rgb: tuple[int, int, int], size: tuple[int, int] = (240, 135)) -> None:
    Image.new("RGB", size, rgb).save(path)


class V310ChineseAestheticsTests(unittest.TestCase):
    def test_four_new_chinese_aesthetic_palettes_pass_wcag_and_zero_tailwind(self) -> None:
        new_names = ("obsidian-silver", "xuan-paper", "apple-mist", "cinema-dusk")
        self.assertGreaterEqual(len(palette.CURATED_PALETTES), 18)
        for name in new_names:
            self.assertIn(name, palette.CURATED_PALETTES)
            cfg = palette.CURATED_PALETTES[name]
            self.assertGreaterEqual(palette.wcag_contrast(cfg["ink"], cfg["bg"]), 7.0, name)
            self.assertGreaterEqual(palette.wcag_contrast(cfg["accent"], cfg["bg"]), 4.5, name)
            pal = palette.build_aesthetic_palette(cfg["accent"], cfg["polarity"], cfg["bg"])
            cr = pal["contrast_report"]
            self.assertGreaterEqual(cr["text_primary"], 7.0, f"{name}: {cr}")
            self.assertGreaterEqual(cr["text_secondary"], 5.0, f"{name}: {cr}")
            self.assertGreaterEqual(cr["text_muted"], 4.5, f"{name}: {cr}")
            self.assertGreaterEqual(cr["accent_text"], 4.5, f"{name}: {cr}")
            self.assertGreaterEqual(cr["white_on_accent_fill"], 4.5, f"{name}: {cr}")
            all_hex = [
                cfg["bg"], cfg["ink"], cfg["accent"], pal["shadow_tint"],
                pal["semantic"]["accent_fill"], pal["semantic"]["accent_text"],
                *pal["accent_scale"].values(), *pal["neutral_scale"].values(), *pal["chart_series"],
            ]
            self.assertEqual(palette.detect_tailwind_hexes(all_hex), [], f"{name} 命中 Tailwind")
            self.assertEqual(len(set(pal["chart_series"])), 6, name)

    def test_three_new_native_crop_masks_ooxml(self) -> None:
        for kind in ("diamond", "semicircle-left", "semicircle-right"):
            self.assertIn(kind, visual_framing.CROP_MASK_KINDS)
        prs = Presentation()
        prs.slide_width = 12192000
        prs.slide_height = 6858000
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        buf = BytesIO()
        Image.new("RGB", (160, 160), (168, 43, 36)).save(buf, format="PNG")

        # diamond -> prstGeom; semicircle-left/right -> 满盒贴边 custGeom + arcTo
        buf.seek(0)
        pic_d = slide.shapes.add_picture(buf, Emu(200000), Emu(200000), Emu(1600000), Emu(1600000))
        self.assertEqual(visual_framing.apply_native_image_crop_shape(pic_d, "diamond"), "diamond")
        prst = pic_d._element.spPr.find(f"{{{visual_framing._NS_A}}}prstGeom")
        self.assertIsNotNone(prst)
        self.assertEqual(prst.get("prst"), "diamond")

        for kind, expected_sw in (("semicircle-left", "10800000"), ("semicircle-right", "-10800000")):
            buf.seek(0)
            pic = slide.shapes.add_picture(buf, Emu(200000), Emu(200000), Emu(1600000), Emu(1600000))
            self.assertEqual(visual_framing.apply_native_image_crop_shape(pic, kind), kind)
            cust = pic._element.spPr.find(f"{{{visual_framing._NS_A}}}custGeom")
            self.assertIsNotNone(cust, f"{kind} 应输出满盒 custGeom")
            arc = cust.find(f".//{{{visual_framing._NS_A}}}arcTo")
            self.assertIsNotNone(arc)
            self.assertEqual(arc.get("swAng"), expected_sw)

    def test_fullbleed_morph_image_preserved_as_native_picture_not_bg(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            td = Path(tmp)
            img_path = td / "scene.png"
            _save_solid_png(img_path, (24, 30, 42), size=(320, 180))
            resolver = html_to_pptx._ManifestAssetResolver(td, td)
            prs = Presentation()
            prs.slide_width = 12192000
            prs.slide_height = 6858000
            blank = prs.slide_layouts[6]

            extracted_morph = {
                "backgroundColor": "rgb(14, 16, 19)",
                "hasExplicitBg": True,
                "transition": "morph",
                "items": [
                    {
                        "kind": "img",
                        "src": "scene.png",
                        "rect": {"x": 0, "y": 0, "w": 1920, "h": 1080},
                        "opacity": 1.0,
                        "motion": {"morphId": "scene-bg"},
                    }
                ],
            }
            stats1, morph_ids = html_to_pptx._build_slide_from_extracted(
                prs, blank, 1, extracted_morph,
                canvas_w=1920, canvas_h=1080, tmp_dir=td, resolver=resolver, prev_morph_ids=set(),
            )
            counts = stats1["emitted"]
            self.assertEqual(counts.get("picture_bg", 0), 0)
            self.assertEqual(counts["img"], 1)
            self.assertIn("scene-bg", morph_ids)
            pics = [sh for sh in prs.slides[0].shapes if sh.shape_type == MSO_SHAPE_TYPE.PICTURE]
            self.assertEqual(len(pics), 1)
            self.assertEqual(pics[0].name, "!!scene-bg")

            # 对照：无 morphId 的全幅底层图仍折叠进原生 <p:bg>
            extracted_static = {
                "backgroundColor": "rgb(14, 16, 19)",
                "hasExplicitBg": True,
                "items": [
                    {
                        "kind": "img",
                        "src": "scene.png",
                        "rect": {"x": 0, "y": 0, "w": 1920, "h": 1080},
                        "opacity": 1.0,
                    }
                ],
            }
            stats2, _ = html_to_pptx._build_slide_from_extracted(
                prs, blank, 2, extracted_static,
                canvas_w=1920, canvas_h=1080, tmp_dir=td, resolver=resolver, prev_morph_ids=morph_ids,
            )
            counts2 = stats2["emitted"]
            self.assertEqual(counts2["picture_bg"], 1)
            self.assertEqual(counts2["img"], 0)

    def test_deck_shell_spatial_morph_css_rotation_flip_and_node_check(self) -> None:
        html = deck_shell.assemble_deck_html(
            [
                {"slide_number": 1, "html": '<div class="type-mega">封面</div><div class="morph-arc-dial" data-morph-id="dial" style="transform:rotate(0deg)"></div>'},
                {"slide_number": 2, "html": '<div class="scrim-left"></div><div class="morph-arc-dial" data-morph-id="dial" style="transform:rotate(45deg)"></div>'},
            ],
            theme={"palette": "xuan-paper", "motion": "cinematic"},
            title="空间运镜自检",
        )
        for cls in (
            ".type-mega", ".type-micro", ".type-ghost-num", ".rule-hairline", ".seal-mark",
            ".scrim-left", ".scrim-right", ".scrim-bottom", ".morph-rail-track", ".morph-rail-thumb",
            ".morph-gallery-card", ".morph-arc-dial", ".cinema-bar-top", ".cinema-bar-bottom",
        ):
            self.assertIn(cls, html)
        self.assertIn("Math.atan2", html)
        self.assertIn("rotate(", html)

        node_exe = shutil.which("node")
        if node_exe:
            scripts = re.findall(r"<script(?:\s[^>]*)?>(.*?)</script>", html, flags=re.S | re.I)
            self.assertTrue(scripts)
            with tempfile.TemporaryDirectory() as tmp:
                js_file = Path(tmp) / "deck_check.js"
                js_file.write_text("\n;\n".join(scripts), encoding="utf-8")
                proc = subprocess.run([node_exe, "--check", str(js_file)], capture_output=True, text=True, timeout=15)
                self.assertEqual(proc.returncode, 0, proc.stderr)

    def test_five_craft_advisories_detect_slop_and_zero_false_positive_on_minimal_deck(self) -> None:
        # 确保 5 项工艺建议均不在阻断清单中
        for code in (
            "flat-type-hierarchy", "excessive-font-families", "random-accent-colors",
            "nested-card-boxes", "cramped-whitespace",
        ):
            self.assertNotIn(code, verify_first_draft.BLOCKING_AESTHETIC_FLAGS)

        with tempfile.TemporaryDirectory() as tmp:
            # 1. 反例丑稿：扁平字号 + 4 字体族 + 3 组彩色填色 + 嵌套容器 + 拥挤排版
            bad = Presentation()
            bad.slide_width = 12192000
            bad.slide_height = 6858000
            for idx in range(3):
                s = bad.slides.add_slide(bad.slide_layouts[6])
                s.background.fill.solid()
                s.background.fill.fore_color.rgb = RGBColor.from_string("F5F0E6")
                if idx == 1:
                    # 扁平字号（20pt vs 16pt = 1.25 < 1.45）+ 4 个非等宽字体族 + >40字正文
                    fonts = ["PingFang SC", "Noto Sans SC", "Microsoft YaHei", "Georgia"]
                    for k, fn in enumerate(fonts):
                        tb = s.shapes.add_textbox(400000, 900000 + k * 1100000, 10800000, 1000000)
                        r = tb.text_frame.paragraphs[0].add_run()
                        r.text = f"第{k + 1}段较长正文内容用于测试扁平字号阶梯与多字体族检测逻辑是否准确触发。"
                        r.font.name = fn
                        r.font.size = Pt(20 if k == 0 else 16)
                        r.font.color.rgb = RGBColor.from_string("1E1B18")
                    # 嵌套容器 + 3 组明显分散色相高饱和填色
                    outer = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 500000, 500000, 11200000, 5800000)
                    outer.fill.solid()
                    outer.fill.fore_color.rgb = RGBColor.from_string("D63B2F")
                    inner = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, 1000000, 1000000, 4000000, 2200000)
                    inner.fill.solid()
                    inner.fill.fore_color.rgb = RGBColor.from_string("1D8F4E")
                    third = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, 5600000, 1000000, 4000000, 2200000)
                    third.fill.solid()
                    third.fill.fore_color.rgb = RGBColor.from_string("2A5FD6")
                else:
                    tb = s.shapes.add_textbox(800000, 1800000, 8000000, 1200000)
                    r = tb.text_frame.paragraphs[0].add_run()
                    r.text = "封面主标题" if idx == 0 else "下一步行动：本周五由产品负责人完成复核并落地"
                    r.font.size = Pt(40 if idx == 0 else 24)
                    r.font.color.rgb = RGBColor.from_string("1E1B18")

            bad_path = Path(tmp) / "slop.pptx"
            bad.save(bad_path)
            rep_bad = verify_first_draft.audit(bad_path, strict_aesthetic=True, delivery_mode="static")
            flags_bad = set(rep_bad["quality"]["anti_ai_flags"])
            advisory_codes = {a["code"] for a in rep_bad["quality"]["craft_advisories"]}
            for expected in (
                "flat-type-hierarchy", "excessive-font-families", "random-accent-colors",
                "nested-card-boxes", "cramped-whitespace",
            ):
                self.assertIn(expected, flags_bad, f"未检出 {expected}，实得 {flags_bad}")
                self.assertIn(expected, advisory_codes)

            # 2. 正例极简高审美稿：45–65% 刻意不对称留白 + 清晰字号阶梯 + 双语 2 中 2 西 + 等宽代码字体豁免
            good = Presentation()
            good.slide_width = 12192000
            good.slide_height = 6858000
            for idx in range(3):
                s = good.slides.add_slide(good.slide_layouts[6])
                s.background.fill.solid()
                s.background.fill.fore_color.rgb = RGBColor.from_string("F5F0E6")
                tb_h = s.shapes.add_textbox(800000, 1000000, 5600000, 1000000)
                rh = tb_h.text_frame.paragraphs[0].add_run()
                rh.text = "极简宣纸高审美主题演说" if idx == 0 else ("核心结构跃迁与效率验证" if idx == 1 else "下一步行动：周五前完成灰度交付")
                rh.font.name = "Noto Serif SC Bold"
                rh.font.size = Pt(38)
                rh.font.color.rgb = RGBColor.from_string("1E1B18")
                if idx == 1:
                    tb_e = s.shapes.add_textbox(800000, 520000, 4000000, 380000)
                    re_ = tb_e.text_frame.paragraphs[0].add_run()
                    re_.text = "ANNUAL OBSERVATION · 2026"
                    re_.font.name = "Bahnschrift"
                    re_.font.size = Pt(14)
                    re_.font.color.rgb = RGBColor.from_string("635B51")
                    tb_b = s.shapes.add_textbox(800000, 2200000, 5400000, 2200000)
                    rb = tb_b.text_frame.paragraphs[0].add_run()
                    rb.text = "左半区集中承载清晰论述，右半区刻意保留约五成留白，形成安静从容的阅读呼吸与聚焦动线。"
                    rb.font.name = "Noto Sans SC Regular"
                    rb.font.size = Pt(18)
                    rb.font.color.rgb = RGBColor.from_string("1E1B18")
                    tb_l = s.shapes.add_textbox(800000, 4100000, 3600000, 380000)
                    rl = tb_l.text_frame.paragraphs[0].add_run()
                    rl.text = "Design System Edition"
                    rl.font.name = "Segoe UI"
                    rl.font.size = Pt(14)
                    rl.font.color.rgb = RGBColor.from_string("635B51")
                    tb_c = s.shapes.add_textbox(800000, 4600000, 4800000, 600000)
                    rc = tb_c.text_frame.paragraphs[0].add_run()
                    rc.text = "palette = 'xuan-paper'"
                    rc.font.name = "Consolas"
                    rc.font.size = Pt(16)
                    rc.font.color.rgb = RGBColor.from_string("A82B24")

            good_path = Path(tmp) / "minimal.pptx"
            good.save(good_path)
            rep_good = verify_first_draft.audit(good_path, strict_aesthetic=True, delivery_mode="static")
            self.assertTrue(rep_good["ok"], rep_good)
            self.assertEqual(rep_good["quality"]["craft_advisories"], [])

    def test_rhythm_uniform_skeleton_and_aesthetic_audit_ai_neon(self) -> None:
        uniform_slides = [
            {"page": 1, "is_cover": True, "char_count": 30},
            {"page": 2, "char_count": 160, "text_box_count": 4},
            {"page": 3, "char_count": 170, "text_box_count": 4},
            {"page": 4, "char_count": 165, "text_box_count": 4},
            {"page": 5, "has_decision": True, "char_count": 80},
        ]
        codes_u = {a["code"] for a in deck_rhythm.audit_deck_rhythm(uniform_slides)["advisories"]}
        self.assertIn("rhythm-uniform-skeleton", codes_u)

        varied_slides = [
            {"page": 1, "is_cover": True, "char_count": 30},
            {"page": 2, "has_chart": True, "char_count": 120},
            {"page": 3, "has_diagram": True, "char_count": 140},
            {"page": 4, "has_media": True, "char_count": 80},
            {"page": 5, "has_decision": True, "char_count": 80},
        ]
        codes_v = {a["code"] for a in deck_rhythm.audit_deck_rhythm(varied_slides)["advisories"]}
        self.assertNotIn("rhythm-uniform-skeleton", codes_v)

        with tempfile.TemporaryDirectory() as tmp:
            td = Path(tmp)
            _save_solid_png(td / "s01.png", (0, 240, 255))  # 高饱和电青霓虹
            _save_solid_png(td / "s02.png", (245, 240, 230))  # 暖米宣纸
            res = aesthetic_audit.audit_render_dir(td, write_overviews=False)
            self.assertTrue(res["ok"])
            self.assertTrue(res["ai_neon_warning"])
            self.assertGreaterEqual(res["pages"][0]["neon_pct"], 0.9)
            self.assertTrue(res["pages"][0]["ai_neon_warning"])
            self.assertFalse(res["pages"][1]["ai_neon_warning"])
            self.assertEqual(res["neon_pages"], ["s01.png"])

    def test_python_S_stdlib_compatibility_for_v310_modules(self) -> None:
        code = (
            f"import sys; sys.path.insert(0, {str(SCRIPTS)!r}); "
            "import deck_rhythm, visual_framing; from motion_kit import palette; "
            "x = visual_framing._build_crop_geom_xml('diamond'); "
            "y = visual_framing._build_crop_geom_xml('semicircle-left'); "
            "r = deck_rhythm.audit_deck_rhythm([{'page': i, 'char_count': 150} for i in range(1, 6)]); "
            "print('xuan-paper' in palette.CURATED_PALETTES, 'diamond' in x, 'arcTo' in y, any(a['code']=='rhythm-uniform-skeleton' for a in r['advisories']))"
        )
        proc = subprocess.run([sys.executable, "-S", "-c", code], capture_output=True, text=True, timeout=15)
        self.assertEqual(proc.returncode, 0, proc.stderr)
        self.assertEqual(proc.stdout.strip(), "True True True True")

    def test_windows_font_hint_does_not_conflate_cjk_sc_with_noto_sans_sc(self) -> None:
        orig_cache = html_to_pptx._INSTALLED_FONT_CACHE
        try:
            html_to_pptx._INSTALLED_FONT_CACHE = {"notosansscvf", "notoserifscvf", "msyh", "deng"}
            self.assertFalse(html_to_pptx._has_local_font_hint("Noto Sans CJK SC"))
            self.assertFalse(html_to_pptx._has_local_font_hint("Noto Serif CJK SC"))
            self.assertTrue(html_to_pptx._has_local_font_hint("Noto Sans SC"))
            self.assertTrue(html_to_pptx._has_local_font_hint("Noto Serif SC"))
            self.assertTrue(html_to_pptx._has_local_font_hint("Microsoft YaHei"))
            _, ea_sans, _ = html_to_pptx.map_fonts("'Plus Jakarta Sans', 'Noto Sans CJK SC', 'Noto Sans SC', 'Microsoft YaHei', sans-serif", 500, font_profile="windows")
            self.assertEqual(ea_sans, "Noto Sans SC")
            _, ea_serif, _ = html_to_pptx.map_fonts("'Georgia', 'Noto Serif CJK SC', 'Noto Serif SC', serif", 700, font_profile="windows")
            self.assertEqual(ea_serif, "Noto Serif SC")
        finally:
            html_to_pptx._INSTALLED_FONT_CACHE = orig_cache


if __name__ == "__main__":
    unittest.main()
