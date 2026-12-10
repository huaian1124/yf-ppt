"""yf-PPT v2.3.0 反 AI 味硬门禁（去 Tailwind 原值、正文 >=14pt、零工具痕迹、反三卡重复/机械交替/错位数字）单测。"""
from __future__ import annotations

from pathlib import Path
import sys
import tempfile
import unittest

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Pt

REPO = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(REPO / "scripts"))
sys.path.insert(0, str(REPO / "engine" / "scripts"))

import html_to_pptx
from motion_kit import palette
import verify_first_draft


def _add_card(slide, x, y, w, h, fill_hex, text, pt=15):
    sh = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h)
    sh.fill.solid()
    sh.fill.fore_color.rgb = RGBColor.from_string(fill_hex)
    tf = sh.text_frame
    p = tf.paragraphs[0]
    r = p.add_run()
    r.text = text
    r.font.size = Pt(pt)
    return sh


class AntiAiGuardrailsV230Tests(unittest.TestCase):
    def test_curated_palettes_contain_zero_tailwind_banned_hexes(self) -> None:
        for name, cfg in palette.CURATED_PALETTES.items():
            pal = palette.build_aesthetic_palette(cfg["accent"], cfg["polarity"], cfg["bg"])
            all_hex = [cfg["bg"], cfg["ink"], cfg["accent"], pal["shadow_tint"]]
            all_hex.extend(pal["accent_scale"].values())
            all_hex.extend(pal["neutral_scale"].values())
            hits = palette.detect_tailwind_hexes(all_hex)
            self.assertEqual(hits, [], f"策展色板 {name} 命中 Tailwind 原值：{hits}")

    def test_strict_aesthetic_catches_ai_smells_on_bad_demo_deck(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            prs = Presentation()
            prs.slide_width = 12192000
            prs.slide_height = 6858000
            # 4 页逐页机械深-浅-深-浅 + Tailwind 色 + 10.5pt 小字 + 工具 DEMO 泄露 + 两页三卡并排 + 编号冲突 + 占位备注
            bgs = ["0F172A", "F8FAFC", "0F172A", "F8FAFC"]
            for idx, bg in enumerate(bgs, 1):
                s = prs.slides.add_slide(prs.slide_layouts[6])
                s.background.fill.solid()
                s.background.fill.fore_color.rgb = RGBColor.from_string(bg)
                if idx > 1:
                    html_to_pptx._apply_slide_transition(s, "morph", 800)
                # 跨页四角跳动装饰大数字
                dec = s.shapes.add_textbox(
                    1000000 if idx % 2 else 9500000,
                    600000 if idx % 2 else 4800000,
                    1500000, 1200000,
                )
                dec.name = "!!big-num"
                r = dec.text_frame.paragraphs[0].add_run()
                r.text = f"0{idx}"
                r.font.size = Pt(48)
                r.font.color.rgb = RGBColor.from_string("EA580C")

                tb = s.shapes.add_textbox(800000, 1400000, 8000000, 1000000)
                r2 = tb.text_frame.paragraphs[0].add_run()
                r2.text = "DEMO · yf-PPT v2.1.0 自测样例" if idx == 1 else f"第一步：这是一段十点五磅的过小正文文本用于验证下限检测"
                r2.font.size = Pt(10.5)
                r2.font.color.rgb = RGBColor.from_string("1E293B" if bg == "F8FAFC" else "E2E8F0")

                if idx in (2, 3):
                    for k in range(3):
                        _add_card(s, 700000 + k * 3600000, 2800000, 3200000, 2600000, "E2E8F0", "空泛口号", pt=10.5)
                s.notes_slide.notes_text_frame.text = "记录、分类、取舍。"

            out = Path(tmp) / "bad_ai.pptx"
            prs.save(out)
            res = verify_first_draft.audit(out, strict_aesthetic=True)
            self.assertFalse(res["ok"])
            flags = set(res["quality"]["anti_ai_flags"])
            for expected in (
                "tailwind-default-palette",
                "tool-or-demo-leak",
                "small-body-font",
                "repeated-three-card-layout",
                "floating-decorative-index",
                "mechanical-polarity-alternation",
                "dual-numbering-conflict",
                "placeholder-notes",
            ):
                self.assertIn(expected, flags, f"未捕获预期反 AI 味标记 {expected}，实得 {flags}")

    def test_clean_curated_deck_passes_strict_aesthetic_with_zero_warnings(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            prs = Presentation()
            prs.slide_width = 12192000
            prs.slide_height = 6858000
            # 按章节极性：P1 深松烟封面，P2-P3 统一暖宣纸浅底，全非 Tailwind 色，正文 16pt，实用备注
            pal_dark = palette.build_aesthetic_palette("#B84A27", "dark", "#151311")
            pal_light = palette.build_aesthetic_palette("#B84A27", "light", "#F6F2EA")
            for idx, (bg, ink, txt, note) in enumerate([
                ("#151311", "#F3EFE7", "个人时间分配复盘：一周 168 小时的真实去向", "开场先抛出上周连续三天实测数据，直接进入核心矛盾。"),
                ("#F6F2EA", "#1D1916", "上周记录 3 天：刷短视频 4.5 小时，专注写代码 2.0 小时", "用具体记录对比理想与现实的落差，说明为何必须重写日程。"),
                ("#F6F2EA", "#1D1916", "调整后连续 14 天保持每日上午 9:00-11:30 深度产出块", "收尾交代可复用的三项作息约束，供听众直接照搬。"),
            ], 1):
                s = prs.slides.add_slide(prs.slide_layouts[6])
                s.background.fill.solid()
                s.background.fill.fore_color.rgb = RGBColor.from_string(bg.lstrip("#"))
                if idx > 1:
                    html_to_pptx._apply_slide_transition(s, "morph", 820)
                sh = s.shapes.add_shape(MSO_SHAPE.OVAL, 8500000 + idx * 400000, 1200000, 2200000, 2200000)
                sh.name = "!!hero-disc"
                sh.rotation = idx * 35.0
                sh.fill.solid()
                sh.fill.fore_color.rgb = RGBColor.from_string(pal_dark["accent"].lstrip("#"))
                tb = s.shapes.add_textbox(800000, 1600000, 7200000, 1800000)
                r = tb.text_frame.paragraphs[0].add_run()
                r.text = txt
                r.font.size = Pt(18 if idx > 1 else 42)
                r.font.color.rgb = RGBColor.from_string(ink.lstrip("#"))
                s.notes_slide.notes_text_frame.text = note

            out = Path(tmp) / "clean.pptx"
            prs.save(out)
            res = verify_first_draft.audit(out, strict_aesthetic=True)
            self.assertTrue(res["ok"], res)
            self.assertEqual(res["warnings"], [])
            self.assertEqual(res["quality"]["anti_ai_flags"], [])

    def test_tool_leak_regex_precision_and_line_chart_label_backing(self) -> None:
        # 精准拦截工具名/版本号/DEMO 痕迹，绝不误伤正常业务词「自测脚本」
        self.assertIsNotNone(verify_first_draft.TOOL_LEAK_RE.search("DEMO · 时间管理"))
        self.assertIsNotNone(verify_first_draft.TOOL_LEAK_RE.search("yf-PPT v2.1.0 自测 · 4 页极简样例"))
        self.assertIsNotNone(verify_first_draft.TOOL_LEAK_RE.search("v2.3.0 内部草稿"))
        self.assertIsNone(verify_first_draft.TOOL_LEAK_RE.search("沉淀开源 ROS2 抓取包与自测脚本"))
        self.assertIsNone(verify_first_draft.TOOL_LEAK_RE.search("V4 真机连续抓取成功率 91.5%"))

        # 验证折线图 <c:dLbls> 自动注入合法 <c:spPr> 暖白衬底挡住横向网格线
        import importlib.util
        from pptx.oxml.ns import qn

        spec = importlib.util.spec_from_file_location("yf_top_build", REPO / "scripts" / "build.py")
        assert spec and spec.loader
        yf_build = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(yf_build)

        prs = Presentation()
        prs.slide_width = 12192000
        prs.slide_height = 6858000
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        yf_build.pptx_chart(
            slide,
            {
                "id": "chart_test_line",
                "type": "line",
                "box": [120, 200, 900, 420],
                "categories": ["V1", "V2", "V3", "V4"],
                "series": [{"name": "成功率", "values": [54.0, 68.5, 82.0, 91.5], "color": "B84A27"}],
                "label_bg": "FDFBF7",
            },
            html_to_pptx.EMU_PER_PX,
            html_to_pptx.EMU_PER_PX,
            palette={"surface_2": "#FDFBF7", "accent": "#B84A27"},
        )
        chart_shapes = [sh for sh in slide.shapes if sh.has_chart]
        self.assertEqual(len(chart_shapes), 1)
        dlbls = chart_shapes[0].chart.plots[0].data_labels._element
        sp_pr = dlbls.find(qn("c:spPr"))
        self.assertIsNotNone(sp_pr, "折线图 data_labels 缺少 c:spPr 防穿线衬底")
        srgb = sp_pr.find(qn("a:solidFill") + "/" + qn("a:srgbClr"))
        self.assertIsNotNone(srgb)
        self.assertEqual(srgb.get("val"), "FDFBF7")
        # 校验 ECMA-376 顺序：c:spPr 位于 c:dLblPos / c:txPr 之前
        children = list(dlbls)
        sp_idx = children.index(sp_pr)
        for after_tag in ("c:txPr", "c:dLblPos"):
            node = dlbls.find(qn(after_tag))
            if node is not None:
                self.assertLess(sp_idx, children.index(node))


if __name__ == "__main__":
    unittest.main()
