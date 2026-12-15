"""v2.16.0 出版级与发布会级视觉美学回归测试：10 套色板与数据色阶、FT/Tufte 图表、Booktabs 三线表、8px 模数与出版组件、尾页光学精工。"""
from __future__ import annotations

from io import BytesIO
from pathlib import Path
import sys
import unittest

from pptx import Presentation
from pptx.enum.text import PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Pt

REPO = Path(__file__).resolve().parents[1]
for _p in (REPO, REPO / "scripts", REPO / "engine" / "scripts"):
    if str(_p) not in sys.path:
        sys.path.insert(0, str(_p))

import deck_shell
from motion_kit import palette
from motion_kit.ooxml import add_decision_action_finale, add_defense_anchor_finale
from scripts import build


class V2160EditorialAestheticsTests(unittest.TestCase):
    def test_ten_curated_palettes_and_harmonious_chart_series(self) -> None:
        self.assertGreaterEqual(len(palette.CURATED_PALETTES), 10)
        for name in ("swiss-stone", "ft-salmon", "midnight-sage"):
            self.assertIn(name, palette.CURATED_PALETTES)

        for name, cfg in palette.CURATED_PALETTES.items():
            pal = palette.build_aesthetic_palette(cfg["accent"], cfg["polarity"], cfg["bg"])
            series = pal["chart_series"]
            self.assertEqual(len(series), 6, f"{name} chart_series 应含 6 支颜色")
            self.assertTrue(pal["muted_series"].startswith("#"))
            # 全部数据系列在对应背景上均达到非文本图形 >= 3.0:1 对比度，且无重复色值
            ref_bg = pal["surfaces"]["surface_2"] if pal["polarity"] == "dark" else pal["surfaces"]["surface_1"]
            self.assertEqual(len(set(series)), 6, f"{name} chart_series 出现重复色：{series}")
            for hx in series:
                self.assertGreaterEqual(palette.wcag_contrast(hx, ref_bg), 3.0, f"{name} 系列色 {hx} 对比度不足")
            self.assertEqual(palette.detect_tailwind_hexes(series), [], f"{name} chart_series 命中 Tailwind")
            css = palette.palette_to_css_vars(pal)
            self.assertIn("--chart-1:", css)
            self.assertIn("--chart-muted:", css)

    def test_ft_tufte_native_charts_gridlines_legend_highlight_area_grad_and_ea_font(self) -> None:
        pal = palette.build_aesthetic_palette("#0D6670", polarity="light", bg_hex="#FFF1E5")
        prs = Presentation()
        prs.slide_width = 12192000
        prs.slide_height = 6858000
        px, py = prs.slide_width / 1920, prs.slide_height / 1080

        # 1. 多系列折线图 + highlight_series：顶置图例、虚线网格、隐藏 Y 轴竖线、铆钉白边点、补齐 <a:ea>
        s1 = prs.slides.add_slide(prs.slide_layouts[6])
        build.pptx_chart(
            s1,
            {
                "id": "ft_line",
                "type": "line",
                "box": [100, 140, 1200, 560],
                "categories": ["Q1", "Q2", "Q3", "Q4"],
                "highlight_series": "东厅",
                "series": [
                    {"name": "东厅", "values": [72, 84, 52, 24]},
                    {"name": "西厅", "values": [48, 60, 36, 12]},
                ],
            },
            px,
            py,
            palette=pal,
        )
        xml1 = s1.shapes[0].chart._chartSpace.xml
        self.assertIn('val="sysDot"', xml1)
        self.assertIn('legendPos val="t"', xml1)
        self.assertIn("<a:ea ", xml1)
        # 非高亮系列使用退后灰 muted_series
        self.assertIn(pal["muted_series"].lstrip("#").upper(), xml1)
        # 铆钉外描边使用画布底色 surface_1 (#FFF1E5)
        self.assertIn("FFF1E5", xml1)

        # 2. 面积图使用纵向渐变半透明衰减（gradFill + alpha），不再死实纯色块
        s2 = prs.slides.add_slide(prs.slide_layouts[6])
        build.pptx_chart(
            s2,
            {
                "id": "ft_area",
                "type": "area",
                "box": [100, 140, 1200, 560],
                "categories": ["Q1", "Q2", "Q3"],
                "series": [{"name": "趋势", "values": [20, 45, 38]}],
            },
            px,
            py,
            palette=pal,
        )
        xml2 = s2.shapes[0].chart._chartSpace.xml
        self.assertIn("<a:gradFill>", xml2)
        self.assertIn('val="32000"', xml2)
        self.assertIn('val="4000"', xml2)

        buf = BytesIO()
        prs.save(buf)
        self.assertGreater(len(buf.getvalue()), 4096)

    def test_booktabs_reading_table_zero_vertical_lines_alignment_and_ea_font(self) -> None:
        pal = palette.build_aesthetic_palette("#C93B2B", polarity="light", bg_hex="#F2F0EB")
        prs = Presentation()
        prs.slide_width = 12192000
        prs.slide_height = 6858000
        s = prs.slides.add_slide(prs.slide_layouts[6])
        build.pptx_chart(
            s,
            {
                "id": "booktabs_demo",
                "type": "line",
                "label_layout": "table",
                "box": [100, 120, 1200, 680],
                "unit": "人",
                "categories": ["20 时", "21 时", "22 时"],
                "series": [
                    {"name": "东厅", "values": [84, 52, 24]},
                    {"name": "西厅", "values": [60, 36, 12]},
                ],
            },
            prs.slide_width / 1920,
            prs.slide_height / 1080,
            palette=pal,
        )
        tbl_shape = next(sh for sh in s.shapes if sh.has_table)
        tbl = tbl_shape.table
        # 禁用 Office 默认表格样式 ID
        tbl_pr = tbl._tbl.find(qn("a:tblPr"))
        self.assertEqual(tbl_pr.findall(qn("a:tableStyleId")), [])

        # 检查三线表结构：零左右竖线、表头顶部主色粗线、首列左对齐、数据列右对齐、含 <a:ea>
        hdr_c0 = tbl.cell(0, 0)
        hdr_c1 = tbl.cell(0, 1)
        data_c0 = tbl.cell(1, 0)
        data_c1 = tbl.cell(1, 1)
        self.assertEqual(hdr_c0.text_frame.paragraphs[0].alignment, PP_ALIGN.LEFT)
        self.assertEqual(hdr_c1.text_frame.paragraphs[0].alignment, PP_ALIGN.RIGHT)
        self.assertEqual(data_c0.text_frame.paragraphs[0].alignment, PP_ALIGN.LEFT)
        self.assertEqual(data_c1.text_frame.paragraphs[0].alignment, PP_ALIGN.RIGHT)

        tc0 = hdr_c0._tc.find(qn("a:tcPr"))
        self.assertIsNotNone(tc0.find(f"./{qn('a:lnL')}/{qn('a:noFill')}"))
        self.assertIsNotNone(tc0.find(f"./{qn('a:lnR')}/{qn('a:noFill')}"))
        top_clr = tc0.find(f"./{qn('a:lnT')}/{qn('a:solidFill')}/{qn('a:srgbClr')}")
        self.assertIsNotNone(top_clr)
        self.assertEqual(top_clr.get("val"), "C93B2B")
        self.assertIsNotNone(data_c1._tc.find(f".//{qn('a:ea')}"))

    def test_deck_shell_spacing_scale_cjk_latin_tracking_and_editorial_components(self) -> None:
        html = deck_shell.assemble_deck_html(
            [{"slide_number": 1, "bg": "#0F1815", "html": '<div class="unified-panel"><table class="editorial-table"></table></div>'}],
            theme={"palette": "midnight-sage"},
            title="博物夜绿出版测试",
        )
        for token in (
            "--sp-1: 8px;",
            "--sp-8: 64px;",
            "--margin-x: 96px;",
            "--chart-1:",
            "--chart-muted:",
            ".track-latin",
            ".track-cjk",
            'html[lang^="zh"] .track-display',
            ".editorial-table",
            ".metric-strip",
            ".editorial-quote",
            ".equation-row",
            "inset 0 1px 0 rgba(255, 255, 255, 0.12)",
        ):
            self.assertIn(token, html)

    def test_ooxml_finale_top_rim_and_defense_metric_unit_cascade(self) -> None:
        prs = Presentation()
        prs.slide_width = 12192000
        prs.slide_height = 6858000

        # 1. 暗底决策尾页含顶部 1px 受光细边
        s_dec = prs.slides.add_slide(prs.slide_layouts[6])
        add_decision_action_finale(
            s_dec, (1920, 1080),
            headline="批准试行方案",
            actions=[{"action": "东厅试行延至 22 时两周", "owner": "运营组", "due": "下周一", "tag": "拍板"}],
            polarity="dark",
            bg_hex="0F1815",
            surface_hex="1A2622",
            ink_hex="F1EFEA",
            muted_hex="B8C2BD",
            accent_fill="8C6830",
            accent_text="C9A46A",
        )
        self.assertIn("!!decision-panel-rim", {sh.name for sh in s_dec.shapes})

        # 2. 答辩记忆锚：顶光边 + 数值/单位同基线级联（纯文本严格保真）
        s_def = prs.slides.add_slide(prs.slide_layouts[6])
        add_defense_anchor_finale(
            s_def, (1920, 1080),
            line1="立足现场实测",
            line2="用真实数据驱动改进",
            anchors=[
                {"value": "99.4%", "label": "产线实测良率"},
                {"value": "3 项", "label": "已落地专利"},
                {"value": 0, "label": "线上严重事故"},
            ],
        )
        names = {sh.name for sh in s_def.shapes}
        self.assertIn("!!defense-bar-rim", names)
        v0 = next(sh for sh in s_def.shapes if sh.name == "!!defense-val-0")
        v1 = next(sh for sh in s_def.shapes if sh.name == "!!defense-val-1")
        v2 = next(sh for sh in s_def.shapes if sh.name == "!!defense-val-2")
        # 文本拼接与原值逐字一致
        self.assertEqual(v0.text, "99.4%")
        self.assertEqual(v1.text, "3 项")
        self.assertEqual(v2.text, "0")
        # 带单位项拆分为大号数字 (36pt) + 小号单位 (18pt) 两个 run
        runs0 = v0.text_frame.paragraphs[0].runs
        self.assertEqual(len(runs0), 2)
        self.assertEqual((runs0[0].text, runs0[0].font.size), ("99.4", Pt(36.0)))
        self.assertEqual((runs0[1].text, runs0[1].font.size), ("%", Pt(18.0)))


if __name__ == "__main__":
    unittest.main()
