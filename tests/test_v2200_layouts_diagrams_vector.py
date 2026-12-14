"""v2.20.0 单元测试：DOM Slot 坐标回填、6 套非对称版式、重叠与遮字检测、CSS 线性渐变原生 OOXML、SVG 双轨矢量与 4 种原生图解。"""
from __future__ import annotations

from io import BytesIO
from pathlib import Path
import sys
import tempfile
import unittest
from zipfile import ZipFile

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
from pptx.util import Pt

REPO = Path(__file__).resolve().parents[1]
for _p in (REPO, REPO / "scripts", REPO / "engine" / "scripts"):
    if str(_p) not in sys.path:
        sys.path.insert(0, str(_p))

import deck_shell
import html_to_pptx
from motion_kit import palette, turns
from motion_kit.ooxml import px
import native_diagrams
from scripts import build, verify_first_draft


class V2200LayoutsDiagramsVectorTests(unittest.TestCase):
    def test_six_asymmetric_layout_classes_present_in_deck_shell(self) -> None:
        html = deck_shell.assemble_deck_html(
            [{"slide_number": 1, "bg": "#FAF8F5", "html": '<div class="layout-asym"></div>'}],
            theme={"palette": "swiss-stone"},
        )
        for cls in (
            ".layout-asym",
            ".layout-asym.is-reversed",
            ".layout-focus-top",
            ".layout-bento",
            ".layout-compare",
            ".layout-timeline",
            ".layout-pocket",
        ):
            self.assertIn(cls, html)

    def test_resolve_slot_boxes_for_charts_diagrams_and_page_turn(self) -> None:
        meta = {
            "title": "槽位测试",
            "slides": [
                {
                    "title": "首屏",
                    "charts": [{"id": "c1", "kind": "bar", "categories": ["A", "B"], "series": [{"name": "S", "values": [1, 2]}]}],
                    "diagrams": [{"id": "d1", "kind": "flow", "items": [{"title": "一"}, {"title": "二"}]}],
                    "motion_layers": [{"type": "page_turn", "style": "focus", "slot": "turn-stage", "z": "front"}],
                }
            ],
        }
        compiled = [{
            "slide": 1,
            "slots": {
                "chart:c1": {"x": 820.2, "y": 210.4, "w": 960.0, "h": 620.0},
                "diagram:d1": {"x": 120.0, "y": 260.0, "w": 640.0, "h": 520.0},
                "slot:turn-stage": {"x": 100.0, "y": 140.0, "w": 1720.0, "h": 800.0},
            },
        }]
        resolved = build.resolve_slot_boxes(meta, compiled, (1920, 1080))
        # 原 meta 不被原地篡改
        self.assertIsNone(meta["slides"][0]["charts"][0].get("box"))
        self.assertEqual(resolved["slides"][0]["charts"][0]["box"], [820.2, 210.4, 960.0, 620.0])
        self.assertEqual(resolved["slides"][0]["diagrams"][0]["box"], [120.0, 260.0, 640.0, 520.0])
        self.assertEqual(resolved["slides"][0]["motion_layers"][0]["box"], [100.0, 140.0, 1720.0, 800.0])

        # 缺失槽位须明确报错
        with self.assertRaises(ValueError):
            build.resolve_slot_boxes(meta, [{"slide": 1, "slots": {}}], (1920, 1080))

    def test_css_linear_gradient_parser_and_native_ooxml_emission(self) -> None:
        g1 = html_to_pptx.parse_css_linear_gradient("linear-gradient(135deg, #1E3A5F 0%, rgba(184, 74, 39, 0.5) 100%)")
        self.assertIsNotNone(g1)
        assert g1 is not None
        self.assertEqual(g1["ooxml_deg"], 45.0)
        self.assertEqual(g1["ooxml_ang"], 2_700_000)
        self.assertEqual(len(g1["stops"]), 2)
        self.assertAlmostEqual(g1["stops"][1]["alpha"], 0.5, places=3)

        g2 = html_to_pptx.parse_css_linear_gradient("linear-gradient(to right, transparent, #223344)")
        self.assertIsNotNone(g2)
        assert g2 is not None
        self.assertEqual(g2["ooxml_deg"], 0.0)
        # transparent 继承相邻色标 RGB 避免发灰
        self.assertEqual(g2["stops"][0]["rgb"], RGBColor(0x22, 0x33, 0x44))
        self.assertEqual(g2["stops"][0]["alpha"], 0.0)

        # 不支持的径向渐变安全返回 None 回退截图
        self.assertIsNone(html_to_pptx.parse_css_linear_gradient("radial-gradient(circle, #fff, #000)"))

        prs = Presentation()
        prs.slide_width = px(1920)
        prs.slide_height = px(1080)
        sl = prs.slides.add_slide(prs.slide_layouts[6])
        sh = html_to_pptx._emit_native_linear_gradient_item(
            sl,
            {
                "nativeLinearGradient": True,
                "backgroundImage": "linear-gradient(180deg, #F2F0EB 0%, rgba(201, 59, 43, 0.25) 100%)",
                "rect": {"x": 100, "y": 100, "w": 600, "h": 240},
                "opacity": 1.0,
                "radiusPx": 16,
                "borders": {},
                "borderStyles": {},
            },
        )
        self.assertIsNotNone(sh)
        grad = sh._element.spPr.find(qn("a:gradFill"))
        self.assertIsNotNone(grad)
        lin = grad.find(qn("a:lin"))
        self.assertEqual(lin.get("ang"), "5400000")
        gs_list = grad.findall(f"{qn('a:gsLst')}/{qn('a:gs')}")
        self.assertEqual(len(gs_list), 2)
        self.assertEqual(gs_list[1].find(f"{qn('a:srgbClr')}/{qn('a:alpha')}").get("val"), "25000")

    def test_dual_track_svg_blip_embedding_roundtrip(self) -> None:
        prs = Presentation()
        prs.slide_width = px(1920)
        prs.slide_height = px(1080)
        sl = prs.slides.add_slide(prs.slide_layouts[6])
        svg_code = '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 120 80" width="120" height="80"><rect width="120" height="80" fill="#B84A27"/></svg>'
        with tempfile.TemporaryDirectory() as tmp:
            png = Path(tmp) / "fallback.png"
            Image.new("RGBA", (120, 80), (184, 74, 39, 255)).save(png, "PNG")
            pic = html_to_pptx._add_picture_fit(sl, png, 200, 200, 240, 160)
            r_id = html_to_pptx.attach_svg_blip(sl, pic, svg_code)
            self.assertIsNotNone(r_id)
            out = Path(tmp) / "svg_dual.pptx"
            prs.save(out)

            # 1. ZIP 内核验 Content_Types、.rels 与 .svg 部件完整性
            with ZipFile(out) as zf:
                names = zf.namelist()
                svg_files = [n for n in names if n.startswith("ppt/media/image_svg_") and n.endswith(".svg")]
                self.assertEqual(len(svg_files), 1)
                self.assertIn(b"<svg", zf.read(svg_files[0]))
                ct_xml = zf.read("[Content_Types].xml").decode("utf-8")
                self.assertIn("image/svg+xml", ct_xml)
                rels_xml = zf.read("ppt/slides/_rels/slide1.xml.rels").decode("utf-8")
                self.assertIn(Path(svg_files[0]).name, rels_xml)
                slide_xml = zf.read("ppt/slides/slide1.xml").decode("utf-8")
                self.assertIn("96DAC541-7B7A-43D3-8B79-37D633B846F1", slide_xml)
                self.assertIn("svgBlip", slide_xml)
            # 2. python-pptx 二次重读无损
            reloaded = Presentation(out)
            self.assertEqual(len(reloaded.slides), 1)
            self.assertEqual(len(reloaded.slides[0].shapes), 1)

    def test_four_native_diagrams_ooxml_and_web_svg(self) -> None:
        pal_light = palette.build_aesthetic_palette("#C93B2B", "light", "#F2F0EB")
        pal_dark = palette.build_aesthetic_palette("#C9A46A", "dark", "#0F1815")
        specs = [
            {
                "id": "d_flow", "kind": "flow", "title": "三步闭环", "box": [120, 180, 1680, 420],
                "highlight": 1, "morph_prefix": "!!diag-flow-",
                "items": [
                    {"tag": "01", "title": "采集", "body": "汇总真实日志与样本"},
                    {"tag": "02", "title": "建模", "body": "构建多维约束与求解"},
                    {"tag": "03", "title": "验证", "body": "双盲抽测与现场复盘"},
                ],
            },
            {
                "id": "d_layers", "kind": "layers", "title": "三层架构", "box": [120, 180, 1680, 620],
                "highlight": 0,
                "items": [
                    {"label": "应用层", "modules": ["规划", "调度", "质检"]},
                    {"label": "引擎层", "modules": ["视觉定位", "运动控制"]},
                    {"label": "硬件层", "modules": ["谐波关节", "力控传感", "端侧算力"]},
                ],
            },
            {
                "id": "d_matrix", "kind": "matrix", "title": "策略象限", "box": [120, 180, 1680, 640],
                "x_label": "实施难度 →", "y_label": "收益 ↑", "highlight": 0,
                "items": [
                    {"tag": "优先", "title": "速赢项", "body": "低成本高收益"},
                    {"tag": "规划", "title": "战略项", "body": "长期护城河"},
                    {"tag": "维持", "title": "常规项", "body": "自动化兜底"},
                    {"tag": "暂缓", "title": "低效项", "body": "控制投入上限"},
                ],
            },
            {
                "id": "d_time", "kind": "timeline", "title": "季度里程碑", "box": [120, 180, 1680, 500],
                "highlight": 2,
                "items": [
                    {"date": "Q1", "title": "原型冻结", "body": "完成核心链路打通"},
                    {"date": "Q2", "title": "产线试点", "body": "单线 24 小时连续压测"},
                    {"date": "Q3", "title": "规模量产", "body": "覆盖 4 个核心车间"},
                ],
            },
        ]
        prs = Presentation()
        prs.slide_width = px(1920)
        prs.slide_height = px(1080)
        for idx, spec in enumerate(specs):
            pal = pal_dark if idx % 2 else pal_light
            svg = native_diagrams.render_diagram_svg(spec, palette=pal)
            self.assertIn("<svg", svg)
            self.assertIn(spec["title"], svg)
            sl = prs.slides.add_slide(prs.slide_layouts[6])
            created = native_diagrams.add_native_diagram(sl, spec, px(1), px(1), palette=pal)
            self.assertGreaterEqual(len(created), 5)
            # 确认全部可编辑文本 >= 14pt 且锁定 <a:ea>
            for sh in created:
                if sh.has_text_frame and sh.text.strip():
                    for p in sh.text_frame.paragraphs:
                        for r in p.runs:
                            self.assertGreaterEqual(r.font.size.pt, 14.0)
                            self.assertIsNotNone(r._r.find(f"{qn('a:rPr')}/{qn('a:ea')}"))
        self.assertTrue(any(s.name == "!!diag-flow-1" for s in prs.slides[0].shapes))

        # 验证离线网页空槽位 SVG 注入
        html_in = '<div class="slide"><div data-yf-native-diagram="d_flow"></div></div>'
        meta = {"slides": [{"diagrams": [specs[0]]}]}
        html_out, found = native_diagrams.prepare_diagrams(html_in, meta, palette=pal_light)
        self.assertEqual(found, {"d_flow"})
        self.assertIn("<svg", html_out)
        self.assertIn("三步闭环", html_out)

    def test_partial_text_overlap_and_front_turn_occlusion_detection(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            # 1. 构造含部分重叠文本框 + 前景实色 scroll 遮字 + 镂空 focus 不误报的 3 页稿
            prs = Presentation()
            prs.slide_width = px(1920)
            prs.slide_height = px(1080)
            for idx in range(3):
                sl = prs.slides.add_slide(prs.slide_layouts[6])
                sl.background.fill.solid()
                sl.background.fill.fore_color.rgb = RGBColor.from_string("F6F1E5")
                tb = sl.shapes.add_textbox(px(140), px(200), px(720), px(160))
                tb.name = f"body-{idx + 1}"
                r = tb.text_frame.paragraphs[0].add_run()
                r.text = f"第 {idx + 1} 页核心实证数据与分析结论"
                r.font.size = Pt(22)
                r.font.color.rgb = RGBColor.from_string("181615")
            # 第 1 页再放一个与之部分重叠的文本框（非完全同框）
            tb_ov = prs.slides[0].shapes.add_textbox(px(300), px(240), px(640), px(160))
            tb_ov.name = "sub-overlap"
            r2 = tb_ov.text_frame.paragraphs[0].add_run()
            r2.text = "这段说明折行后与上方正文发生部分重叠"
            r2.font.size = Pt(18)
            r2.font.color.rgb = RGBColor.from_string("181615")

            # 第 2 页挂载前景实色 scroll 翻页覆盖文字区（应触发 turn-occludes-text）
            turns.add_turn(prs, 1, {"style": "scroll", "box": [100, 120, 1720, 820], "z": "front"})
            # 第 3 页挂载前景镂空 focus 框线覆盖文字区（仅边框无填充，不应误报）
            turns.add_turn(prs, 2, {"style": "focus", "box": [100, 120, 1720, 820], "z": "front"})

            out = Path(tmp) / "overlap.pptx"
            prs.save(out)
            rep = verify_first_draft.audit(out, strict_aesthetic=True, delivery_mode="static")
            overlaps = rep["quality"]["layout_overlaps"]
            kinds = {(o["page"], o["kind"]) for o in overlaps}
            self.assertIn((1, "text-partial-overlap"), kinds)
            self.assertIn((2, "turn-occludes-text"), kinds)
            # 第 3 页 focus 镂空框线（主框 noFill）不应因为大框本身报错
            self.assertIn("text-partial-overlap", rep["quality"]["anti_ai_flags"])
            self.assertIn("turn-occludes-text", rep["quality"]["anti_ai_flags"])


if __name__ == "__main__":
    unittest.main()
