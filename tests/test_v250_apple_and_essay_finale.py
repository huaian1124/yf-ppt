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
        self.assertEqual(len(palette.CURATED_PALETTES), 7)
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


if __name__ == "__main__":
    unittest.main()
