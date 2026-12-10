"""yf-PPT v2.1.0 字体排版审美、大标 Kerning、双字体强对比预设与环境染色柔影单测。"""
from __future__ import annotations

from pathlib import Path
import sys
import unittest

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn

REPO = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(REPO / "scripts"))
sys.path.insert(0, str(REPO / "engine" / "scripts"))

import deck_shell
import html_to_pptx
from motion_kit import ooxml


class TypographyAndShadowV210Tests(unittest.TestCase):
    def test_windows_map_fonts_avoids_arial_black_and_macos_ghost_cjk(self) -> None:
        # Windows 下高字重无衬线不再粗暴回退 Arial Black，且跳过不存在的 Hiragino Sans GB
        latin, ea, bold = html_to_pptx.map_fonts(
            "'Plus Jakarta Sans', 'Hiragino Sans GB', 'PingFang SC', 'Noto Sans SC', 'Microsoft YaHei', sans-serif",
            800,
            font_profile="windows",
        )
        self.assertNotEqual(latin, "Arial Black")
        self.assertEqual(latin, "Segoe UI")
        self.assertNotIn(ea, ("Hiragino Sans GB", "PingFang SC"))
        self.assertTrue(bold)

        # 工业数字栈在 Windows 优先采用 Bahnschrift（或本机实装现代字体），不退化为 Arial Black
        num_latin, _, _ = html_to_pptx.map_fonts(
            "'Bahnschrift', 'Space Grotesk', 'Noto Sans SC', sans-serif",
            800,
            font_profile="windows",
        )
        self.assertEqual(num_latin, "Bahnschrift")

        # 衬线展示大标在 Windows 映射 Georgia + 东亚衬线（Noto Serif SC / SimSun）
        ser_latin, ser_ea, _ = html_to_pptx.map_fonts(
            "'Georgia', 'Noto Serif SC', 'STSongti-SC-Bold', serif",
            700,
            font_profile="windows",
        )
        self.assertEqual(ser_latin, "Georgia")
        self.assertIn(ser_ea, ("Noto Serif SC", "SimSun"))

    def test_display_runs_enable_ooxml_kerning_while_small_body_omits(self) -> None:
        prs = Presentation()
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        tb = slide.shapes.add_textbox(100000, 100000, 4000000, 1000000)
        p = tb.text_frame.paragraphs[0]
        r_big = p.add_run()
        r_big.text = "AVATAR 2026"
        html_to_pptx._set_run_fonts(r_big, "Georgia", "Noto Serif SC", font_size_px=52.0)
        self.assertEqual(r_big._r.get_or_add_rPr().get("kern"), "1200")

        r_small = p.add_run()
        r_small.text = "body"
        html_to_pptx._set_run_fonts(r_small, "Segoe UI", "Noto Sans SC", font_size_px=20.0)
        self.assertIsNone(r_small._r.get_or_add_rPr().get("kern"))

    def test_editorial_tech_preset_and_tinted_shadows(self) -> None:
        _, disp, body, num, _ = deck_shell._build_font_faces("editorial-tech")
        self.assertIn("Noto Serif SC", disp)
        self.assertIn("Noto Sans SC", body)
        self.assertIn("Bahnschrift", num)

        prs = Presentation()
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        sh = slide.shapes.add_shape(MSO_SHAPE.OVAL, 100000, 100000, 500000, 500000)
        ooxml.set_outer_shadow(sh, "lens-soft")
        clr = sh._element.find(f".//{qn('a:outerShdw')}/{qn('a:srgbClr')}")
        self.assertIsNotNone(clr)
        # 默认冷墨蓝环境染色影，不再是死黑 000000
        self.assertEqual(clr.get("val"), "071324")

        ooxml.set_outer_shadow(sh, "lens-soft", tint_hex="#24150E")
        clr2 = sh._element.find(f".//{qn('a:outerShdw')}/{qn('a:srgbClr')}")
        self.assertEqual(clr2.get("val"), "24150E")


if __name__ == "__main__":
    unittest.main()
