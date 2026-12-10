"""yf-PPT v2.2.0 × yf-aesthetic 深度融合（OKLCH 色阶、微染中性灰、随境柔影、图表继承与灰度分层审计）单测。"""
from __future__ import annotations

import json
from pathlib import Path
import sys
import tempfile
import unittest

from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.oxml.ns import qn

REPO = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(REPO / "scripts"))
sys.path.insert(0, str(REPO / "engine" / "scripts"))

import aesthetic_audit
import build
import deck_shell
import motion_kit
from motion_kit import palette


class AestheticFusionV220Tests(unittest.TestCase):
    def test_oklch_palette_generates_monotonic_scale_and_tinted_neutrals(self) -> None:
        # 暖橙品牌 → 中性灰自动带极微暖倾向（R > B），且色阶 50→900 感知亮度严格单调递减
        warm = palette.build_aesthetic_palette("#EA580C", polarity="dark")
        ls = [palette.hex_to_oklch(warm["accent_scale"][k])[0] for k in ("50", "100", "200", "300", "400", "600", "700", "800", "900")]
        self.assertEqual(ls, sorted(ls, reverse=True))
        wr, _, wb = palette._parse_hex(warm["neutral_scale"]["200"])
        self.assertGreaterEqual(wr, wb)
        self.assertNotEqual(warm["shadow_tint"], "#000000")
        # 深色模式三级表面明度递增：surface_1 < surface_2 < surface_3
        s1L = palette.hex_to_oklch(warm["surfaces"]["surface_1"])[0]
        s2L = palette.hex_to_oklch(warm["surfaces"]["surface_2"])[0]
        s3L = palette.hex_to_oklch(warm["surfaces"]["surface_3"])[0]
        self.assertTrue(s1L < s2L < s3L)

        # 冷蓝品牌 → 中性灰自动带极微冷倾向（B >= R）
        cool = palette.build_aesthetic_palette("#2563EB", polarity="light")
        cr, _, cb = palette._parse_hex(cool["neutral_scale"]["200"])
        self.assertGreaterEqual(cb, cr)
        # 暖/冷两种品牌的自动环境染色阴影色不同
        self.assertNotEqual(warm["shadow_tint"], cool["shadow_tint"])

    def test_deck_shell_injects_oklch_tokens_and_optical_classes(self) -> None:
        html = deck_shell.assemble_deck_html(
            slides=[{"slide_number": 1, "html": '<div class="s1"><h1>OKLCH Test</h1></div>'}],
            title="OKLCH Demo",
            theme={"font_style": "editorial-tech", "accent": "#EA580C", "polarity": "dark", "bg": "#0B1117"},
        )
        self.assertIn("--accent-500:", html)
        self.assertIn("--neutral-950:", html)
        self.assertIn("--surface-3:", html)
        self.assertIn("--shadow-tint:", html)
        self.assertIn("hanging-punctuation:", html)
        self.assertIn(".kpi-pair", html)

    def test_chart_and_motion_inherit_theme_palette_without_hardcoded_old_green(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            (root / "web").mkdir(parents=True)
            (root / "web" / "theme.json").write_text(
                json.dumps({"accent": "#C8102E", "polarity": "dark", "bg": "#1A1214"}, ensure_ascii=False),
                encoding="utf-8",
            )
            prs = Presentation()
            prs.slide_width = 12192000
            prs.slide_height = 6858000
            s1 = prs.slides.add_slide(prs.slide_layouts[6])
            pal = palette.load_deck_palette(root)
            build.pptx_chart(
                s1,
                {
                    "id": "c1",
                    "type": "column",
                    "box": [100, 100, 800, 400],
                    "categories": ["A", "B"],
                    "series": [{"name": "S", "values": [10, 20]}],
                },
                prs.slide_width / 1920,
                prs.slide_height / 1080,
                palette=pal,
            )
            # 图表不再退化为旧硬编码绿色 357767 / A6BDB3
            chart_xml = s1.shapes[0].chart._chartSpace.xml
            self.assertNotIn("357767", chart_xml)
            self.assertNotIn("A6BDB3", chart_xml)
            self.assertIn("C8102E", chart_xml)

            # 动效阴影自动读取暖红深底对应的环境染色，不再写死 071324 或 000000
            meta = {"canvas": [1920, 1080], "slides": [{"motion_layers": [{"type": "folding_fan", "state": "open", "blades": 5}]}]}
            motion_kit.apply_deck_motion_layers(prs, meta, root)
            fan = next(sh for sh in s1.shapes if sh.name == "!!fan_a_1")
            shdw_clr = fan._element.find(f".//{qn('a:outerShdw')}/{qn('a:srgbClr')}")
            self.assertIsNotNone(shdw_clr)
            self.assertEqual(shdw_clr.get("val"), pal["shadow_tint"].lstrip("#"))
            self.assertNotIn(shdw_clr.get("val"), ("000000", "071324"))

    def test_aesthetic_audit_detects_flat_gray_slide_and_builds_dual_overviews(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            d = Path(tmp)
            # s01: 高层级清晰页（深底 + 亮白大块标题区）
            im1 = Image.new("RGB", (640, 360), (14, 22, 32))
            ImageDraw.Draw(im1).rectangle((60, 60, 560, 160), fill=(248, 250, 252))
            im1.save(d / "s01.png")
            # s02: 发灰发平反例页（全灰 120..145，去色后无主次）
            im2 = Image.new("RGB", (640, 360), (130, 132, 136))
            ImageDraw.Draw(im2).rectangle((60, 60, 560, 160), fill=(152, 154, 158))
            im2.save(d / "s02.png")

            res = aesthetic_audit.audit_render_dir(d, write_overviews=True)
            self.assertTrue(res["ok"])
            self.assertEqual(res["slides"], 2)
            self.assertFalse(res["pages"][0]["flat_warning"])
            self.assertTrue(res["pages"][1]["flat_warning"])
            self.assertEqual(len(res["warnings"]), 1)
            self.assertTrue((d / "overview-color.png").is_file())
            self.assertTrue((d / "overview-grayscale.png").is_file())


if __name__ == "__main__":
    unittest.main()
