"""yf-PPT v3.3.0 专项回归测试：HTML/PPTX 双端逐页色板、多版式官方模板路由、旧 PPT 一键翻新、双轴组合图与热力矩阵。"""
from __future__ import annotations

import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt

REPO = Path(__file__).resolve().parents[1]
SCRIPTS = REPO / "scripts"
ENGINE = REPO / "engine" / "scripts"
for _p in (REPO, SCRIPTS, ENGINE):
    if str(_p) not in sys.path:
        sys.path.insert(0, str(_p))

import advanced_charts
import build
import com_renderer
import html_to_pptx
import native_diagrams
import ooxml_theme
import redesign_pptx
from tests._inproc import call_main


def _create_multi_layout_official_template(path: Path) -> None:
    """构造带多语义版式（封面 / 章节过渡 / 空白内容 / 封底致谢）与不同 LOGO 禁区的模拟官方模板。"""
    prs = Presentation()
    prs.slide_width = 12192000
    prs.slide_height = 6858000
    # 重命名内置版式以模拟真实高校/企业官方多母版模板
    if len(prs.slide_layouts) >= 7:
        from lxml import etree

        prs.slide_layouts[0].name = "官方封面 Cover"
        prs.slide_layouts[1].name = "标准正文 Content"
        prs.slide_layouts[2].name = "章节过渡 Section"
        prs.slide_layouts[5].name = "封底致谢 Finale"
        prs.slide_layouts[6].name = "空白 Blank"
        # 在封面母版左侧注入深蓝品牌竖条，在空白母版顶部注入学校页眉横栏
        ns_p = "http://schemas.openxmlformats.org/presentationml/2006/main"
        ns_a = "http://schemas.openxmlformats.org/drawingml/2006/main"
        def _inject_rect(layout, sid: int, name: str, x: int, y: int, cx: int, cy: int, hex_fill: str) -> None:
            sp_tree = layout._element.find(f".//{{{ns_p}}}spTree")
            sp = etree.fromstring(
                f'<p:sp xmlns:p="{ns_p}" xmlns:a="{ns_a}">'
                f'<p:nvSpPr><p:cNvPr id="{sid}" name="{name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
                f'<p:spPr><a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
                f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
                f'<a:solidFill><a:srgbClr val="{hex_fill}"/></a:solidFill></p:spPr></p:sp>'
            )
            sp_tree.append(sp)

        _inject_rect(prs.slide_layouts[0], 901, "CoverBrandBar", 0, 0, 762000, 6858000, "1D4E89")
        _inject_rect(prs.slide_layouts[6], 902, "HeaderBar", 0, 0, 12192000, 635000, "ECEFF4")
    # 放 1 页示例旧页验证 drop_existing_slides
    s0 = prs.slides.add_slide(prs.slide_layouts[0])
    s0.shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(1)).text = "模板示例页"
    prs.save(path)


def _create_ugly_legacy_pptx(path: Path) -> None:
    """构造一份典型的土味旧 PPT（含标题、密集要点、数据指标、原生柱状图、原生表格、讲稿与 1 个隐藏页）。"""
    prs = Presentation()
    prs.slide_width = 12192000
    prs.slide_height = 6858000

    # P1: 封面
    s1 = prs.slides.add_slide(prs.slide_layouts[6])
    t1 = s1.shapes.add_textbox(Inches(1), Inches(2), Inches(10), Inches(1.2))
    r1 = t1.text_frame.paragraphs[0].add_run()
    r1.text = "2026 华东智能制造工厂降本增效汇报"
    r1.font.size = Pt(36)
    sub1 = s1.shapes.add_textbox(Inches(1), Inches(3.5), Inches(9), Inches(0.8))
    r1b = sub1.text_frame.paragraphs[0].add_run()
    r1b.text = "运营工程部 · 第四季度复盘"
    r1b.font.size = Pt(20)
    s1.notes_slide.notes_text_frame.text = "各位领导好，今天汇报华东工厂四季度降本增效成果。"

    # P2: 隐藏页（翻新必须跳过）
    s_hid = prs.slides.add_slide(prs.slide_layouts[6])
    s_hid._element.set("show", "0")
    s_hid.shapes.add_textbox(Inches(1), Inches(1), Inches(6), Inches(1)).text = "内部草稿隐藏页"

    # P3: 含原生柱状图页
    s2 = prs.slides.add_slide(prs.slide_layouts[6])
    t2 = s2.shapes.add_textbox(Inches(0.8), Inches(0.5), Inches(10), Inches(0.8))
    r2 = t2.text_frame.paragraphs[0].add_run()
    r2.text = "季度单位制造成本持续下降"
    r2.font.size = Pt(28)
    b2 = s2.shapes.add_textbox(Inches(0.8), Inches(1.4), Inches(5), Inches(2))
    b2.text_frame.paragraphs[0].text = "引入自动化视觉质检后返工率大幅降低。"
    cd = CategoryChartData()
    cd.categories = ["Q1", "Q2", "Q3", "Q4"]
    cd.add_series("单件成本", (142.0, 128.0, 114.0, 96.0))
    s2.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(6), Inches(1.5), Inches(6.5), Inches(4.5), cd)
    s2.notes_slide.notes_text_frame.text = "四季度单件成本从 142 元降至 96 元。"

    # P4: 核心指标页
    s3 = prs.slides.add_slide(prs.slide_layouts[6])
    t3 = s3.shapes.add_textbox(Inches(0.8), Inches(0.5), Inches(10), Inches(0.8))
    r3 = t3.text_frame.paragraphs[0].add_run()
    r3.text = "产线关键经营指标达成"
    r3.font.size = Pt(28)
    for idx, line in enumerate(["98.6% 全年产线综合良率提升", "32% 单件能耗较去年同期降幅", "14.5天 库存周转周期缩短天数"]):
        tb = s3.shapes.add_textbox(Inches(0.8), Inches(1.8 + idx * 1.3), Inches(10), Inches(1.0))
        tb.text_frame.paragraphs[0].text = line

    # P5: 表格 + 结语
    s4 = prs.slides.add_slide(prs.slide_layouts[6])
    t4 = s4.shapes.add_textbox(Inches(0.8), Inches(0.5), Inches(10), Inches(0.8))
    r4 = t4.text_frame.paragraphs[0].add_run()
    r4.text = "下季度推进计划"
    r4.font.size = Pt(28)
    tbl = s4.shapes.add_table(3, 3, Inches(0.8), Inches(1.8), Inches(10), Inches(2.5)).table
    for r_i, row in enumerate([["事项", "负责人", "时间"], ["二期机械臂导入", "自动化组", "1月"], ["能耗监控上线", "工艺部", "2月"]]):
        for c_i, val in enumerate(row):
            tbl.cell(r_i, c_i).text = val
    prs.save(path)


class V330TemplatesRedesignChartsTests(unittest.TestCase):
    def test_multi_layout_template_inspection_and_role_routing(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            td = Path(tmp)
            tpl = td / "official.pptx"
            _create_multi_layout_official_template(tpl)

            info = ooxml_theme.inspect_template_master(tpl)
            self.assertTrue(info["ok"])
            self.assertIn("layout_roles", info)
            roles = info["layout_roles"]
            self.assertIn("cover", roles)
            self.assertIn("section", roles)
            self.assertIn("finale", roles)
            self.assertIn("blank", roles)

            # 每个 layout 拥有独立 safe_box_px（封面左竖条避让后 x > 120px；空白页顶部横栏避让后 y > 100px）
            cover_meta = info["layouts"][roles["cover"]]
            blank_meta = info["layouts"][roles["blank"]]
            self.assertGreater(cover_meta["safe_box_px"][0], 120.0)
            self.assertGreater(blank_meta["safe_box_px"][1], 100.0)

            # manifest 构建时按 slide_roles 自动路由封面/章节/空白/封底母版，且清理未填充占位框
            manifest = {
                "manifest_version": 1,
                "title": "多母版验证",
                "canvas": {"width": 1920, "height": 1080},
                "slides": [
                    {"slideIdx": i, "backgroundColor": "rgba(0,0,0,0)", "hasExplicitBg": False, "items": []}
                    for i in range(1, 5)
                ],
            }
            out_pptx = td / "routed.pptx"
            res = html_to_pptx.build_pptx_from_manifest(
                manifest,
                {},
                out_pptx,
                do_audit=False,
                template_path=tpl,
                slide_roles={1: "cover", 2: "section", 3: "blank", 4: "finale"},
            )
            self.assertTrue(res["ok"])
            prs = Presentation(out_pptx)
            self.assertEqual(len(prs.slides), 4)
            self.assertEqual(prs.slides[0].slide_layout.name, "官方封面 Cover")
            self.assertEqual(prs.slides[1].slide_layout.name, "章节过渡 Section")
            self.assertEqual(prs.slides[2].slide_layout.name, "空白 Blank")
            self.assertEqual(prs.slides[3].slide_layout.name, "封底致谢 Finale")
            # 未填充的正文/标题占位框必须被清理，不得留下“单击此处添加标题”空框
            for s in prs.slides:
                non_meta_phs = [
                    p for p in s.placeholders
                    if (p.placeholder_format.type is not None) and str(p.placeholder_format.type) not in ("DATE (16)", "FOOTER (15)", "SLIDE_NUMBER (13)")
                ]
                self.assertEqual(non_meta_phs, [], f"{s.slide_layout.name} 残留未清理占位框")

    def test_dual_end_per_slide_palette_parity_in_html_preview(self) -> None:
        # 深色主稿中第 2 页为浅色宣纸，HTML SVG 预览必须随第 2 页切换深墨文字色而非沿用深色稿浅白字
        dark_deck_pal = build.resolve_slide_palette({"palette": "cinema-dusk"}, {})
        meta = {
            "slides": [
                {"title": "暗色封面", "palette": "cinema-dusk"},
                {
                    "title": "浅色宣纸图解页",
                    "palette": "xuan-paper",
                    "diagrams": [
                        {
                            "id": "d1",
                            "kind": "flow",
                            "title": "三步流程",
                            "items": [
                                {"tag": "01", "title": "步骤一", "body": "输入校验"},
                                {"tag": "02", "title": "步骤二", "body": "原生输出"},
                            ],
                        }
                    ],
                },
            ]
        }
        slide_pals = build._build_slide_palettes_map(meta, dark_deck_pal)
        self.assertEqual(slide_pals[1]["polarity"], "dark")
        self.assertEqual(slide_pals[2]["polarity"], "light")
        html_in = (
            '<section class="slide" data-slide="1">封面</section>'
            '<section class="slide" data-slide="2"><div data-yf-native-diagram="d1"></div></section>'
        )
        html_out, found = native_diagrams.prepare_diagrams(html_in, meta, palette=dark_deck_pal, slide_palettes=slide_pals)
        self.assertEqual(found, {"d1"})
        # 宣纸浅底上注入的 SVG 标题必须使用深墨色（非 cinema-dusk 的浅白 #ECEAE4）
        self.assertNotIn("#ECEAE4", html_out)
        self.assertIn("<svg", html_out)

    def test_combo_and_heatmap_advanced_charts_svg_pptx_and_python_S(self) -> None:
        self.assertIn("combo", advanced_charts.ADVANCED_CHART_KINDS)
        self.assertIn("heatmap", advanced_charts.ADVANCED_CHART_KINDS)

        combo_spec = {
            "id": "rev-combo",
            "kind": "combo",
            "title": "营收规模与同比增速",
            "box": [120, 180, 1020, 620],
            "categories": ["Q1", "Q2", "Q3", "Q4"],
            "bar_series": {"name": "营收", "values": [120, 155, 192, 240], "unit": "亿"},
            "line_series": {"name": "同比增速", "values": [12.0, 18.5, 22.0, 26.4], "unit": "%"},
        }
        heat_spec = {
            "id": "plant-heat",
            "kind": "heatmap",
            "title": "多产线综合评分矩阵",
            "box": [120, 180, 1020, 620],
            "rows": ["一号工厂", "二号工厂", "三号工厂"],
            "cols": ["定位精度", "一次良率", "节拍效率"],
            "values": [[92, 88, 76], [85, 96, 91], [78, 84, 94]],
            "unit": "分",
        }
        svg_c = advanced_charts.render_advanced_chart_svg(combo_spec)
        svg_h = advanced_charts.render_advanced_chart_svg(heat_spec)
        self.assertIn("营收规模与同比增速", svg_c)
        self.assertIn("26.4%", svg_c)
        self.assertIn("多产线综合评分矩阵", svg_h)
        self.assertIn("一号工厂", svg_h)

        # PPTX 原生双端写入（验证坐标已从 144 DPI 正确换算为英寸不越界、热力图生成原生表格）
        prs = Presentation()
        prs.slide_width = 12192000
        prs.slide_height = 6858000
        s1 = prs.slides.add_slide(prs.slide_layouts[6])
        c_shapes = advanced_charts.add_advanced_chart(s1, combo_spec, 6350.0, 6350.0)
        self.assertGreaterEqual(len(c_shapes), 8)
        for sh in c_shapes:
            self.assertLessEqual(sh.left + sh.width, prs.slide_width + 50000)

        s2 = prs.slides.add_slide(prs.slide_layouts[6])
        h_shapes = advanced_charts.add_advanced_chart(s2, heat_spec, 6350.0, 6350.0)
        self.assertTrue(any(getattr(sh, "has_table", False) for sh in h_shapes))

        # python -S 纯标准库兼容校验
        code = (
            f"import sys; sys.path.insert(0, {str(SCRIPTS)!r}); "
            "import advanced_charts as ac; "
            "print('combo' in ac.ADVANCED_CHART_KINDS, 'heatmap' in ac.ADVANCED_CHART_KINDS)"
        )
        proc = subprocess.run([sys.executable, "-S", "-c", code], capture_output=True, text=True, timeout=15)
        self.assertEqual(proc.returncode, 0, proc.stderr)
        self.assertEqual(proc.stdout.strip(), "True True")

    def test_redesign_pptx_preserves_source_charts_tables_notes_and_skips_hidden(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            td = Path(tmp)
            legacy = td / "legacy.pptx"
            _create_ugly_legacy_pptx(legacy)
            before_bytes = legacy.read_bytes()

            out_deck = td / "redesigned"
            res = call_main(redesign_pptx.main, [str(legacy), "--out", str(out_deck), "--atmosphere", "auto", "--compact"])
            self.assertEqual(res.returncode, 0, res.stderr + res.stdout)
            summary = json.loads(res.stdout)
            self.assertTrue(summary["ok"])
            self.assertEqual(summary["slides"], 4)  # 跳过 1 个隐藏页
            self.assertGreaterEqual(summary["charts_preserved"], 1)
            self.assertGreaterEqual(summary["tables_extracted"], 1)
            self.assertGreaterEqual(summary["notes_preserved"], 2)

            # 源 PPTX 100% 字节级未触碰
            self.assertEqual(legacy.read_bytes(), before_bytes)
            self.assertTrue((out_deck / "yf-deck.json").is_file())
            self.assertTrue((out_deck / "redesign-plan.json").is_file())
            manifest = json.loads((out_deck / "yf-deck.json").read_text(encoding="utf-8"))
            self.assertEqual(len(manifest["slides"]), 4)
            self.assertEqual(manifest["slides"][0]["recipe"], "cover-dusk-push")
            self.assertEqual(manifest["slides"][-1]["recipe"], "finale-fade")
            self.assertTrue(any(s.get("charts") for s in manifest["slides"]))

    def test_com_renderer_cli_missing_file_returns_nonzero_json(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            td = Path(tmp)
            res = call_main(com_renderer.main, [str(td / "nonexistent.pptx"), "--out-dir", str(td / "out"), "--compact"])
            self.assertEqual(res.returncode, 2)
            payload = json.loads(res.stdout)
            self.assertFalse(payload["ok"])


if __name__ == "__main__":
    unittest.main()
