"""yf-PPT v2.4.0 单元测试：同心圆角、4 项扩展 Anti-Slop 门禁、参考图调色板提取、真 2K 清晰度与极端边界压测。"""
from __future__ import annotations

from io import BytesIO
import json
from pathlib import Path
import sys
import tempfile
import unittest

from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Pt

REPO = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(REPO / "scripts"))
sys.path.insert(0, str(REPO / "engine" / "scripts"))

import deck_shell
import extract_palette
import html_to_pptx
from motion_kit import ooxml, palette
import verify_first_draft
from cinematic import video as cinematic_video


class V240TwoKAntiSlopAndPaletteTests(unittest.TestCase):
    def test_concentric_radius_tokens_and_classes_injected(self) -> None:
        html = deck_shell.assemble_deck_html(
            [{"slide_number": 1, "html": '<div class="r-concentric-wrap"><div class="r-concentric-inner">Hi</div></div>'}],
            theme={"palette": "warm-editorial"},
            title="同心圆角测试",
        )
        self.assertIn("--r-outer:", html)
        self.assertIn("--r-inner: max(0px, calc(var(--r-outer) - var(--r-pad)))", html)
        self.assertIn(".r-concentric-wrap", html)
        self.assertIn(".r-concentric-inner", html)

    def test_v240_anti_slop_catches_emoji_wall_cliche_purple_and_lowres_bg(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            prs = Presentation()
            prs.slide_width = 12192000
            prs.slide_height = 6858000
            s = prs.slides.add_slide(prs.slide_layouts[6])
            # 植入低清全幅底图（1280x720 < 1920）
            buf = BytesIO()
            Image.new("RGB", (1280, 720), (24, 22, 20)).save(buf, format="JPEG", quality=80)
            buf.seek(0)
            s.shapes.add_picture(buf, 0, 0, prs.slide_width, prs.slide_height)

            # 紫蓝 AI 默认双色 + Emoji 刷屏 + 假人名 + 文字墙（>180字）
            tb1 = s.shapes.add_textbox(800000, 1200000, 9000000, 2600000)
            r1 = tb1.text_frame.paragraphs[0].add_run()
            r1.text = "🚀💡🎯 Sarah Chen at Acme Corp：" + "这是一段用于压测文字墙检测的超长空泛描述。" * 12
            r1.font.size = Pt(16)
            r1.font.color.rgb = RGBColor.from_string("6366F1")

            tb2 = s.shapes.add_textbox(800000, 4200000, 9000000, 900000)
            r2 = tb2.text_frame.paragraphs[0].add_run()
            r2.text = "第二块采用紫色强调用于触发紫蓝科技风拦截。"
            r2.font.size = Pt(16)
            r2.font.color.rgb = RGBColor.from_string("A855F7")

            out = Path(tmp) / "slop.pptx"
            prs.save(out)
            rep = verify_first_draft.audit(out, strict_aesthetic=True)
            self.assertFalse(rep["ok"])
            flags = set(rep["quality"]["anti_ai_flags"])
            for expected in ("ai-purple-gradient", "emoji-spam", "wall-of-text", "ai-cliche-names"):
                self.assertIn(expected, flags, f"未捕获 {expected}，实得 {flags}")
            self.assertEqual(rep["quality"]["min_fullbleed_width_px"], 1280)
            self.assertFalse(rep["quality"]["hi_res_2k_ready"])
            self.assertTrue(any("低于 1080p" in w for w in rep["warnings"]))

    def test_engineering_symbols_never_false_positive_emoji_and_2k_bg_passes(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            prs = Presentation()
            prs.slide_width = 12192000
            prs.slide_height = 6858000
            s = prs.slides.add_slide(prs.slide_layouts[6])
            buf = BytesIO()
            Image.new("RGB", (2560, 1440), (246, 242, 234)).save(buf, format="JPEG", quality=80)
            buf.seek(0)
            s.shapes.add_picture(buf, 0, 0, prs.slide_width, prs.slide_height)
            tb = s.shapes.add_textbox(800000, 1600000, 9000000, 1400000)
            r = tb.text_frame.paragraphs[0].add_run()
            r.text = "• 60℃ 高温 × ≥91.5% 抓取 · 林知远 — 2.4s 节拍"
            r.font.size = Pt(16)
            r.font.color.rgb = RGBColor.from_string("1D1916")
            s.notes_slide.notes_text_frame.text = "这页用真实实验温度、抓取成功率和节拍说明落地效果。"
            out = Path(tmp) / "clean_2k.pptx"
            prs.save(out)
            rep = verify_first_draft.audit(out, strict_aesthetic=True)
            self.assertTrue(rep["ok"], rep)
            self.assertEqual(rep["warnings"], [])
            self.assertEqual(rep["quality"]["anti_ai_flags"], [])
            self.assertEqual(rep["quality"]["min_fullbleed_width_px"], 2560)
            self.assertTrue(rep["quality"]["hi_res_2k_ready"])

    def test_extract_palette_avoids_tailwind_and_writes_valid_theme_json(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            # 构造刻意使用 Tailwind slate + orange 的参考图，验证提取器自动微调避开禁用原值
            ref_img = Path(tmp) / "ref_poster.png"
            im = Image.new("RGB", (400, 240), (15, 23, 42))  # #0F172A Tailwind slate-900
            ImageDraw.Draw(im).rectangle((40, 40, 220, 140), fill=(234, 88, 12))  # #EA580C Tailwind orange-600
            im.save(ref_img)

            out_theme = Path(tmp) / "web" / "theme.json"
            rc = extract_palette.main([str(ref_img), "--out", str(out_theme), "--title", "视觉基准", "--compact"])
            self.assertEqual(rc, 0)
            theme = json.loads(out_theme.read_text(encoding="utf-8"))
            self.assertEqual(theme["polarity"], "dark")
            self.assertEqual(palette.detect_tailwind_hexes([theme["bg"], theme["ink"], theme["accent"]]), [])
            # 确认可直接喂给 palette 引擎无异常且零 Tailwind 命中
            pal = palette.build_aesthetic_palette(theme["accent"], theme["polarity"], theme["bg"])
            self.assertTrue(pal["shadow_tint"].startswith("#"))

    def test_true_2k_optical_lens_scale_and_1440p60_level51_budget(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            src = Path(tmp) / "photo.jpg"
            Image.new("RGB", (1920, 1080), (140, 90, 60)).save(src, quality=85)
            png_bytes = ooxml.build_optical_lens_png(src, (576, 576))
            with Image.open(BytesIO(png_bytes)) as out_im:
                # 默认 1.5x 真 2K 密度：576 * 1.5 = 864
                self.assertEqual(out_im.size, (864, 864))

        # 校验 1440p60 档位宏块速率严格落在 H.264 Level 5.1 (983,040 MB/s) 以内
        self.assertIn("1440p60", cinematic_video.PRESETS)
        (w, h), fps, level, max_kbps = cinematic_video.PRESETS["1440p60"]
        self.assertEqual((w, h, fps, level), (2560, 1440, 60, 51))
        mb_per_sec = (w // 16) * (h // 16) * fps
        self.assertLessEqual(mb_per_sec, 983_040)
        self.assertEqual(cinematic_video.POSTER_2K, (2560, 1440))

    def test_worst_case_long_tracked_uppercase_eyebrow_gets_safe_width_padding(self) -> None:
        prs = Presentation()
        prs.slide_width = 12192000
        prs.slide_height = 6858000
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        tb = {
            "align": "left",
            "lines": [{
                "x": 120.0, "y": 80.0, "w": 420.0, "h": 28.0,
                "runs": [{
                    "text": "EXTRAORDINARILY LONG TRACKED UPPERCASE EYEBROW 2026",
                    "fontFamily": "Bahnschrift, sans-serif",
                    "fontSize": 24.0, "fontWeight": 700,
                    "letterSpacingPx": 1.2, "color": "#D8D0C4",
                }],
            }],
        }
        sh = html_to_pptx.add_native_textbox(slide, tb, canvas_w=1920.0)
        self.assertIsNotNone(sh)
        # 原始宽 420px (210pt)，安全扩宽至少 +22% (~512px = 256pt) 杜绝跨端末字裁切
        self.assertGreaterEqual(sh.width / 12700.0, 250.0)


if __name__ == "__main__":
    unittest.main()
