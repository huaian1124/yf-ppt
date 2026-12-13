"""yf-PPT v2.5.0 单元测试：Apple HIG WCAG 自动校准、apple-keynote、统一发丝面板、电影随笔尾页、双层视差与三帧视频对比度。"""
from __future__ import annotations

import os
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import unittest
from zipfile import ZipFile

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Pt

REPO = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(REPO / "scripts"))
sys.path.insert(0, str(REPO / "engine" / "scripts"))

import deck_shell
import html_to_pptx
from motion_kit import apply_deck_motion_layers, palette
import verify_first_draft
from cinematic import video as cinematic_video


class V250AppleAndEssayFinaleTests(unittest.TestCase):
    def test_all_seven_curated_palettes_pass_wcag_aa_and_apple_blue_calibration(self) -> None:
        self.assertIn("apple-keynote", palette.CURATED_PALETTES)
        self.assertGreaterEqual(len(palette.CURATED_PALETTES), 7)
        # 验证 #007AFF 配白字原值 4.02:1 被精确校准至 >=4.5:1
        self.assertLess(palette.wcag_contrast("#007AFF", "#FFFFFF"), 4.5)
        fixed_blue = palette.ensure_contrast_hex("#007AFF", "#FFFFFF", 4.5)
        self.assertGreaterEqual(palette.wcag_contrast(fixed_blue, "#FFFFFF"), 4.5)

        for name, cfg in palette.CURATED_PALETTES.items():
            pal = palette.build_aesthetic_palette(cfg["accent"], cfg["polarity"], cfg["bg"])
            cr = pal["contrast_report"]
            self.assertGreaterEqual(cr["text_primary"], 7.0, f"{name} text_primary 对比度不足：{cr}")
            self.assertGreaterEqual(cr["text_secondary"], 5.0, f"{name} text_secondary 对比度不足：{cr}")
            self.assertGreaterEqual(cr["text_muted"], 4.5, f"{name} text_muted 对比度不足：{cr}")
            self.assertGreaterEqual(cr["accent_text"], 4.5, f"{name} accent_text 对比度不足：{cr}")
            self.assertGreaterEqual(cr["white_on_accent_fill"], 4.5, f"{name} white_on_accent_fill 对比度不足：{cr}")
            self.assertEqual(
                palette.detect_tailwind_hexes([cfg["bg"], cfg["ink"], cfg["accent"], pal["semantic"]["accent_fill"], pal["semantic"]["accent_text"]]),
                [],
                f"{name} 命中 Tailwind 原值",
            )

    def test_deck_shell_injects_apple_tokens_unified_panel_and_triple_a11y_queries(self) -> None:
        html = deck_shell.assemble_deck_html(
            [{"slide_number": 1, "html": '<div class="unified-panel"><div class="hairline-row">A</div></div>'}],
            theme={"palette": "apple-keynote"},
            title="Apple Keynote 样式测试",
        )
        for needle in (
            "--accent-fill:",
            "--accent-text:",
            "--ease-spring: cubic-bezier(0.32, 0.72, 0, 1)",
            "--shadow-card:",
            "--shadow-panel:",
            ".unified-panel",
            ".hairline-row",
            ".track-display",
            ".glass-clear-dim",
            "prefers-reduced-motion: reduce",
            "prefers-reduced-transparency: reduce",
            "prefers-contrast: more",
        ):
            self.assertIn(needle, html)

    def test_parallax_pair_and_visual_essay_finale_pass_timing_and_strict_audit(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            bg = root / "ocean_2k.jpg"
            fg = root / "plane.png"
            Image.new("RGB", (2560, 1440), (14, 42, 74)).save(bg, quality=85)
            Image.new("RGBA", (600, 360), (240, 244, 248, 220)).save(fg)

            prs = Presentation()
            prs.slide_width, prs.slide_height = 12192000, 6858000
            s1 = prs.slides.add_slide(prs.slide_layouts[6])
            s2 = prs.slides.add_slide(prs.slide_layouts[6])
            # 第 1 页保留高对比可编辑眉标（演示 2 页视差过渡进入尾页）
            tb1 = s1.shapes.add_textbox(800000, 420000, 4600000, 360000)
            r1 = tb1.text_frame.paragraphs[0].add_run()
            r1.text = "OCEAN / HORIZON · OPENING"
            r1.font.size = Pt(14)
            r1.font.color.rgb = RGBColor.from_string("F4EFE6")
            html_to_pptx._apply_slide_transition(s2, "morph", 1200)
            s1.notes_slide.notes_text_frame.text = "第 1 页高空定场画面停顿一秒，引导评委进入收束意境。"
            s2.notes_slide.notes_text_frame.text = "第 2 页云海与客机双层视差平移，四拍错拍淡入收尾金句。"

            meta = {
                "canvas": [1920, 1080],
                "slides": [
                    {
                        "title": "定场",
                        "motion_layers": [
                            {"type": "parallax_pair", "bg_image": bg.name, "subject_image": fg.name, "bg_offset": [60, -25], "fg_offset": [-18, 12], "scrim_alpha": 0.30},
                        ],
                    },
                    {
                        "title": "封神尾页",
                        "motion_layers": [
                            {"type": "parallax_pair", "bg_image": bg.name, "subject_image": fg.name, "bg_offset": [-80, 35], "fg_offset": [22, -16], "fg_scale": 1.04, "scrim_alpha": 0.34},
                            {
                                "type": "visual_essay_finale",
                                "pocket": "low_left",
                                "kicker": "ABOVE / THE SURFACE",
                                "line1": "向上的高度",
                                "line2": "源于向下的积累",
                                "sub": "在真实工程现场持续打磨，用可验证结果回应时代命题。",
                                "tl": "OCEAN / ICEBERG · VISUAL ESSAY",
                                "tr": "12 / 12",
                                "bl": "在别人看不见的地方沉淀自己，才能走得更稳更远。",
                                "br": "—— 2027",
                                "stagger": True,
                            },
                        ],
                    },
                ],
            }
            injected = apply_deck_motion_layers(prs, meta, root)
            self.assertGreaterEqual(injected, 10)
            out = root / "essay_finale.pptx"
            prs.save(out)

            # 1. 时序 XML 零缺陷
            self.assertEqual(html_to_pptx.audit_pptx_timing_xml(out), [])
            # 2. 强门禁零错误零告警
            rep = verify_first_draft.audit(out, strict_aesthetic=True)
            self.assertTrue(rep["ok"], rep)
            self.assertEqual(rep["warnings"], [])
            self.assertIn("parallax_pair", rep["quality"]["organic_primitives"])
            self.assertIn("visual_essay_finale", rep["quality"]["organic_primitives"])
            # 3. 媒体流去重校验（2 页复用 1 份 bg + 1 份 fg，仅 2 份媒体）
            with ZipFile(out) as zf:
                media = [n for n in zf.namelist() if n.startswith("ppt/media/")]
                self.assertEqual(len(media), 2)

    def test_verify_first_draft_catches_low_contrast_native_text_on_solid_bg(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            prs = Presentation()
            prs.slide_width, prs.slide_height = 12192000, 6858000
            s = prs.slides.add_slide(prs.slide_layouts[6])
            s.background.fill.solid()
            s.background.fill.fore_color.rgb = RGBColor.from_string("F6F2EA")
            tb = s.shapes.add_textbox(800000, 1600000, 8000000, 1200000)
            r = tb.text_frame.paragraphs[0].add_run()
            r.text = "这是一段对比度极低的浅灰正文，投屏上完全看不清。"
            r.font.size = Pt(15)
            r.font.color.rgb = RGBColor.from_string("D2CEC6")
            s.notes_slide.notes_text_frame.text = "这是用于核验静态纯底文本低对比度检测的测试用例。"
            out = Path(tmp) / "low_contrast.pptx"
            prs.save(out)
            rep = verify_first_draft.audit(out, strict_aesthetic=True)
            self.assertFalse(rep["ok"])
            self.assertIn("low-contrast-native-text", rep["quality"]["anti_ai_flags"])

    def test_video_3frame_wcag_catches_late_white_splash_and_passes_with_scrim(self) -> None:
        ffmpeg = os.environ.get("YF_PPT_FFMPEG") or shutil.which("ffmpeg")
        ffprobe = os.environ.get("YF_PPT_FFPROBE") or shutil.which("ffprobe")
        if not ffmpeg or not ffprobe:
            self.skipTest("三帧视频对比度测试需要 ffmpeg 和 ffprobe。")
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            # 构造前半段深蓝（正常）、后半段纯白浪花涌入的 1.5s 压测视频
            src = root / "splash.mp4"
            subprocess.run(
                [
                    ffmpeg, "-nostdin", "-v", "error",
                    "-f", "lavfi", "-i", "color=c=#0A2240:s=640x360:r=20:d=1.0",
                    "-f", "lavfi", "-i", "color=c=#F4F8FC:s=640x360:r=20:d=0.6",
                    "-filter_complex", "[0:v][1:v]concat=n=2:v=1:a=0[v]",
                    "-map", "[v]", "-c:v", "libx264", "-preset", "ultrafast", str(src),
                ],
                check=True, timeout=30,
            )
            bad = cinematic_video.audit_video_frames_contrast(src, ffmpeg, ffprobe)
            self.assertFalse(bad["ok"], bad)
            self.assertTrue(bad["frames"][0]["ok"])
            self.assertFalse(bad["frames"][2]["ok"])
            self.assertGreater(bad["recommended_scrim_left"], 0.35)

    def test_v251_dark_hairline_glass_discipline_and_pangu_spacing(self) -> None:
        # 1. 深色 data-polarity="dark" 发丝线/阴影自适应 + liquid-glass.css 三重无障碍降级
        html = deck_shell.assemble_deck_html(
            [{"slide_number": 1, "bg": "#151311", "html": '<div class="unified-panel"><div class="hairline-row">暗底发丝</div></div>'}],
            theme={"palette": "apple-keynote"},
            title="深色自适应测试",
        )
        self.assertIn('[data-polarity="dark"]', html)
        self.assertIn("--hairline: rgba(255, 255, 255, 0.14)", html)
        glass_css = (REPO / "assets" / "liquid-glass.css").read_text(encoding="utf-8")
        for tok in (".glass-clear-dim", "prefers-reduced-transparency: reduce", "prefers-contrast: more"):
            self.assertIn(tok, glass_css)

        # 2. verify_deck.audit_html_glass_discipline 精准捕获正文滥用玻璃与表格玻璃
        import verify_deck

        with tempfile.TemporaryDirectory() as tmp:
            bad_html = Path(tmp) / "bad_glass.html"
            bad_html.write_text(
                '<section class="slide"><div data-yf-glass="clear">A</div><div data-yf-glass="clear">B</div>'
                '<div data-yf-glass="tinted"><table><tr><td>1</td></tr></table></div></section>',
                encoding="utf-8",
            )
            warns = verify_deck.audit_html_glass_discipline(bad_html)
            self.assertTrue(any("liquid-glass-overuse" in w for w in warns), warns)
            self.assertTrue(any("liquid-glass-on-table" in w for w in warns), warns)

            # 3. 盘古空格低误报检测：抓出 6+ 处中英粘连，但不误伤 ROS2/1080p/2026年/AI
            prs = Presentation()
            prs.slide_width, prs.slide_height = 12192000, 6858000
            s = prs.slides.add_slide(prs.slide_layouts[6])
            s.background.fill.solid()
            s.background.fill.fore_color.rgb = RGBColor.from_string("F5F5F7")
            tb = s.shapes.add_textbox(800000, 1400000, 9000000, 1800000)
            r = tb.text_frame.paragraphs[0].add_run()
            r.text = "使用Python开发并接入Apple规范，基于Design系统完成Slide构建，输出Native文件支持Keynote展示。"
            r.font.size = Pt(15)
            r.font.color.rgb = RGBColor.from_string("1D1D1F")
            s.notes_slide.notes_text_frame.text = "用于验证中英文词密集粘连时触发盘古空格轻预警。"
            sticky_pptx = Path(tmp) / "sticky.pptx"
            prs.save(sticky_pptx)
            rep = verify_first_draft.audit(sticky_pptx)
            self.assertIn("cjk-latin-spacing", rep["quality"]["anti_ai_flags"])

            # 工程合法写法不误报
            prs2 = Presentation()
            prs2.slide_width, prs2.slide_height = 12192000, 6858000
            s2 = prs2.slides.add_slide(prs2.slide_layouts[6])
            s2.background.fill.solid()
            s2.background.fill.fore_color.rgb = RGBColor.from_string("F5F5F7")
            tb2 = s2.shapes.add_textbox(800000, 1400000, 9000000, 1800000)
            r2 = tb2.text_frame.paragraphs[0].add_run()
            r2.text = "2026年跑通 ROS2 与 C++17 真机抓取，支持 1080p 与 120fps，3C产线AI落地达91.5%。"
            r2.font.size = Pt(15)
            r2.font.color.rgb = RGBColor.from_string("1D1D1F")
            s2.notes_slide.notes_text_frame.text = "用于验证常见工程术语与日期数字写法不会被盘古空格误报。"
            clean_pptx = Path(tmp) / "clean_eng.pptx"
            prs2.save(clean_pptx)
            rep2 = verify_first_draft.audit(clean_pptx, strict_aesthetic=True)
            self.assertNotIn("cjk-latin-spacing", rep2["quality"]["anti_ai_flags"])


if __name__ == "__main__":
    unittest.main()
