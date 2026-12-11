"""yf-PPT v2.5.0 单元测试：剧场百叶、侧边深度电梯轨、舞台锚点、叠卡手风琴镜像、正交轴视差与反动效单调门禁。"""
from __future__ import annotations

from pathlib import Path
import sys
import tempfile
import unittest

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Pt

REPO = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(REPO / "scripts"))
sys.path.insert(0, str(REPO / "engine" / "scripts"))

import deck_shell
import html_to_pptx
import motion_kit
import verify_first_draft


def _make_photo(path: Path, size: tuple[int, int] = (1920, 1080), color: tuple[int, int, int] = (20, 42, 78)) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    Image.new("RGB", size, color).save(path, format="JPEG", quality=88)


def _add_body(slide, text: str, top_emu: int = 1600000) -> None:
    tb = slide.shapes.add_textbox(900000, top_emu, 7200000, 900000)
    r = tb.text_frame.paragraphs[0].add_run()
    r.text = text
    r.font.size = Pt(18)
    r.font.color.rgb = RGBColor.from_string("F2F1EC")


class TheaterAndArchetypesV250Tests(unittest.TestCase):
    def test_blinds_transition_supported_in_deck_shell_and_html_to_pptx(self) -> None:
        html = deck_shell.assemble_deck_html(
            [
                {"slide_number": 1, "bg": "#121824", "transition": "none", "html": "<div>幕布</div>"},
                {"slide_number": 2, "bg": "#121824", "transition": "blinds", "transition_dur": 1100, "html": "<h1>主标</h1>"},
                {"slide_number": 3, "bg": "#121824", "transition": "blinds-horz", "transition_dur": 980, "html": "<h1>致谢</h1>"},
            ],
            theme={"palette": "cobalt-press"},
            title="百叶切换契约",
        )
        self.assertIn('data-transition="blinds"', html)
        self.assertIn('data-transition="blinds-horz"', html)

        prs = Presentation()
        s1 = prs.slides.add_slide(prs.slide_layouts[6])
        s2 = prs.slides.add_slide(prs.slide_layouts[6])
        self.assertEqual(html_to_pptx._apply_slide_transition(s1, "blinds", 1100), "blinds")
        self.assertEqual(html_to_pptx._apply_slide_transition(s2, "blinds-horz", 960), "blinds")
        self.assertIn('<p:blinds dir="vert"/>', s1._element.xml)
        self.assertIn('<p:blinds dir="horz"/>', s2._element.xml)

    def test_full_theater_hub_spoke_pipeline_passes_strict_aesthetic_without_folding_fan(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            _make_photo(root / "assets" / "skyline.jpg", (2560, 1440), (24, 48, 88))
            _make_photo(root / "assets" / "bridge.jpg", (2560, 1440), (18, 34, 62))

            prs = Presentation()
            prs.slide_width = 12192000
            prs.slide_height = 6858000
            slides = [prs.slides.add_slide(prs.slide_layouts[6]) for _ in range(7)]

            # S1 纯幕布空页（由 S2 bookend_blinds 揭幕）
            _add_body(slides[1], "精密电控架构 2026 年度汇报")
            _add_body(slides[2], "舞台主视觉升起：核心指标 98.4%")
            _add_body(slides[3], "Hub 总览：三项关键能力与 3 组实测")
            _add_body(slides[4], "Spoke 01 详情：叠卡手风琴右侧扇出")
            _add_body(slides[5], "Spoke 03 镜像：正交轴全幅视差与左侧手风琴")
            _add_body(slides[6], "感谢各位评委聆听，敬请批评指正")

            for i in range(2, 6):
                html_to_pptx._apply_slide_transition(slides[i], "morph", 820)

            meta = {
                "canvas": [1920, 1080],
                "slides": [
                    {"motion_layers": []},
                    {"motion_layers": [
                        {"type": "bookend_blinds", "dir": "vert", "dur_ms": 1100},
                        {"type": "stage_anchor", "image": "assets/skyline.jpg", "state": "hidden"},
                    ]},
                    {"motion_layers": [
                        {"type": "stage_anchor", "image": "assets/skyline.jpg", "state": "stage", "scrim_alpha": 0.25},
                        {"type": "depth_rail", "mode": "linear", "progress": 0.2},
                    ]},
                    {"motion_layers": [
                        {"type": "stage_anchor", "image": "assets/skyline.jpg", "state": "corner", "corner": "bottom_right"},
                        {"type": "depth_rail", "mode": "depth", "level": "hub"},
                        {"type": "accordion_deck", "state": "stowed", "side": "right", "count": 3},
                    ]},
                    {"motion_layers": [
                        {"type": "depth_rail", "mode": "depth", "level": "detail"},
                        {"type": "accordion_deck", "state": "open", "side": "right", "cards": [
                            {"title": "精准恒流斩波", "body": "1/4 细分输出 800 脉冲/圈，低速平稳无抖动。"},
                            {"title": "双定时器解耦", "body": "T1 高优输出脉冲，T0 每 4 ms 推进指数斜坡。"},
                            {"title": "光耦电源隔离", "body": "5 V 逻辑侧与 12 V 功率侧独立分地抗干扰。"},
                        ]},
                        {"type": "parallax_frame", "image": "assets/bridge.jpg", "state": "off_right", "scrim_alpha": 0.0},
                    ]},
                    {"motion_layers": [
                        {"type": "depth_rail", "mode": "depth", "level": "detail"},
                        {"type": "parallax_frame", "image": "assets/bridge.jpg", "state": "full", "scrim_alpha": 0.34},
                        {"type": "accordion_deck", "state": "open", "side": "left", "count": 2},
                    ]},
                    {"motion_layers": [
                        {"type": "bookend_blinds", "dir": "vert", "dur_ms": 1050},
                    ]},
                ],
            }

            injected = motion_kit.apply_deck_motion_layers(prs, meta, root)
            self.assertGreaterEqual(injected, 12)

            # 校验 S6 parallax_frame 严格位于文字下方（Z 轴锁底，杜绝原片半程切字）
            s6_tree = list(slides[5].shapes._spTree)
            pframe_el = next(sh._element for sh in slides[5].shapes if sh.name == "!!pframe-main")
            text_el = next(sh._element for sh in slides[5].shapes if sh.has_text_frame and "Spoke 03" in sh.text)
            self.assertLess(s6_tree.index(pframe_el), s6_tree.index(text_el))

            # 校验 S6 镜像手风琴卡片落在左半区（side="left"）
            s6_acc = next(sh for sh in slides[5].shapes if sh.name == "!!acc-card-1")
            self.assertLess(s6_acc.left, prs.slide_width * 0.25)

            # 校验 S4 stowed 叠卡位于画布底边外且零阴影
            s4_acc = next(sh for sh in slides[3].shapes if sh.name == "!!acc-card-1")
            self.assertGreaterEqual(s4_acc.top, prs.slide_height)
            self.assertNotIn("outerShdw", s4_acc._element.xml)

            # 校验 depth_rail sysDot 虚线与深度坐标差
            s4_dot = next(sh for sh in slides[3].shapes if sh.name == "!!rail-dot")
            s5_dot = next(sh for sh in slides[4].shapes if sh.name == "!!rail-dot")
            s4_track = next(sh for sh in slides[3].shapes if sh.name == "!!rail-track")
            self.assertIn('val="sysDot"', s4_track._element.xml)
            self.assertLess(s4_dot.top, s5_dot.top)

            out_pptx = root / "theater.pptx"
            prs.save(out_pptx)
            rep = verify_first_draft.audit(out_pptx, strict_aesthetic=True)
            self.assertTrue(rep["ok"], rep)
            self.assertEqual(rep["warnings"], [], rep["warnings"])
            self.assertEqual(rep["quality"]["anti_ai_flags"], [])
            prims = set(rep["quality"]["organic_primitives"])
            for expected in ("bookend_blinds", "depth_rail", "stage_anchor", "accordion_deck", "parallax_frame"):
                self.assertIn(expected, prims, prims)
            self.assertNotIn("folding_fan", prims)
            self.assertEqual(rep["quality"]["hero_morph_ratio"], 1.0)
            self.assertEqual(rep["quality"]["rhythm_transitions"], 2)

    def test_guardrails_flag_overused_blinds_and_monotonous_folding_fan(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            prs = Presentation()
            prs.slide_width = 12192000
            prs.slide_height = 6858000
            slides = [prs.slides.add_slide(prs.slide_layouts[6]) for _ in range(6)]
            for idx, s in enumerate(slides, 1):
                _add_body(s, f"第 {idx} 页测试正文，包含实测数据 {idx * 12}%。")
                if idx > 1:
                    html_to_pptx._apply_slide_transition(s, "morph", 820)

            meta = {
                "canvas": [1920, 1080],
                "slides": [
                    {"motion_layers": [{"type": "folding_fan", "state": "folded", "blades": 5}]},
                    {"motion_layers": [{"type": "bookend_blinds"}, {"type": "folding_fan", "state": "open", "blades": 5}]},
                    {"motion_layers": [{"type": "bookend_blinds"}, {"type": "folding_fan", "state": "folded", "blades": 5}]},
                    {"motion_layers": [{"type": "bookend_blinds"}, {"type": "folding_fan", "state": "open", "blades": 5}]},
                    {"motion_layers": [{"type": "folding_fan", "state": "folded", "blades": 5}]},
                    {"motion_layers": [{"type": "bookend_blinds"}]},
                ],
            }
            motion_kit.apply_deck_motion_layers(prs, meta, root)
            out_pptx = root / "abuse.pptx"
            prs.save(out_pptx)
            rep = verify_first_draft.audit(out_pptx)
            flags = set(rep["quality"]["anti_ai_flags"])
            self.assertIn("overused-blinds", flags, rep)
            self.assertIn("monotonous-motion", flags, rep)

    def test_perf_optimizations_rotor_png8_border_merge_and_opaque_trim(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            img1 = root / "assets" / "a.jpg"
            img2 = root / "assets" / "b.jpg"
            _make_photo(img1, (1600, 900), (24, 58, 112))
            _make_photo(img2, (1600, 900), (140, 62, 40))

            # 1. edge_rotor 默认 PNG8 量化远小于未量化 32-bit RGBA，且 rail 态无阴影、隐藏 hub 共享缓存
            q_bytes = motion_kit.ooxml.build_edge_rotor_png([img1, img2], size=880, quantize=True)
            raw_bytes = motion_kit.ooxml.build_edge_rotor_png([img1, img2], size=880, quantize=False)
            self.assertLess(len(q_bytes), len(raw_bytes) * 0.45)

            prs = Presentation()
            prs.slide_width = 12192000
            prs.slide_height = 6858000
            s1 = prs.slides.add_slide(prs.slide_layouts[6])
            s2 = prs.slides.add_slide(prs.slide_layouts[6])
            meta = {
                "canvas": [1920, 1080],
                "slides": [
                    {"motion_layers": [{"type": "edge_rotor", "state": "wing", "accent": "234B8E", "hub": "132645", "images": ["assets/a.jpg", "assets/b.jpg"]}]},
                    {"motion_layers": [{"type": "edge_rotor", "state": "rail", "cx": 2274, "diameter": 880, "accent": "234B8E", "hub": "132645", "images": ["assets/a.jpg", "assets/b.jpg"]}]},
                ],
            }
            motion_kit.apply_deck_motion_layers(prs, meta, root)
            r2 = next(sh for sh in s2.shapes if sh.name == "!!rotor-wheel")
            self.assertNotIn("outerShdw", r2._element.xml)
            out_p = root / "rotor_dedup.pptx"
            prs.save(out_p)
            import zipfile
            with zipfile.ZipFile(out_p) as zf:
                media = [n for n in zf.namelist() if n.startswith("ppt/media/")]
                self.assertEqual(len(media), 1, media)

            # 2. 3+1 强调边卡片合并为 2 shape（而非 5 shape）
            s3 = prs.slides.add_slide(prs.slide_layouts[6])
            before = len(s3.shapes)
            html_to_pptx._emit_box_item(s3, {
                "rect": {"x": 100, "y": 100, "w": 600, "h": 180},
                "bg": "rgb(255, 255, 255)",
                "opacity": 1.0,
                "radiusPx": 12.0,
                "borders": {
                    "top": [1.0, "rgb(217, 220, 226)"],
                    "right": [1.0, "rgb(217, 220, 226)"],
                    "bottom": [1.0, "rgb(217, 220, 226)"],
                    "left": [6.0, "rgb(35, 75, 142)"],
                },
                "borderStyles": {"top": "solid", "right": "solid", "bottom": "solid", "left": "solid"},
            })
            self.assertEqual(len(s3.shapes) - before, 2)

            # 3. 含纯透明留白的伪透明截图自动裁边并压缩为轻量 JPEG
            padded = Image.new("RGBA", (1200, 700), (0, 0, 0, 0))
            inner = Image.new("RGBA", (1000, 600), (65, 98, 142, 255))
            padded.paste(inner, (100, 50))
            pad_path = root / "padded_photo.png"
            padded.save(pad_path, format="PNG")
            pic = html_to_pptx._add_picture_fit(s3, pad_path, 100.0, 100.0, 600.0, 350.0, tmp_dir=root / "tmp", trim_opaque_padding=True)
            self.assertIsNotNone(pic)
            self.assertEqual(pic.image.ext.lower(), "jpg")


if __name__ == "__main__":
    unittest.main()
