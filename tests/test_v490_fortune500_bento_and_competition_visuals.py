"""yf-PPT v4.9.0 回归测试：五百强战略屋/二维象限/哈维球原生图解、旗舰 Bento/MBB 高管/竞品矩阵三配方与第 21 套深蓝色板。"""
from __future__ import annotations

import subprocess
import sys
import tempfile
import unittest
import xml.etree.ElementTree as ET
from pathlib import Path

REPO = Path(__file__).resolve().parents[1]
SCRIPTS = REPO / "scripts"
if str(SCRIPTS) not in sys.path:
    sys.path.insert(0, str(SCRIPTS))


class TestV490Fortune500BentoAndCompetitionVisuals(unittest.TestCase):
    def test_executive_navy_palette_zero_tailwind_and_wcag_aa(self) -> None:
        from motion_kit.palette import CURATED_PALETTES, TAILWIND_BANNED_HEXES, wcag_contrast
        import procedural_art
        import scene_recipes as sr

        self.assertGreaterEqual(len(CURATED_PALETTES), 21)
        self.assertIn("executive-navy", CURATED_PALETTES)
        cfg = CURATED_PALETTES["executive-navy"]
        self.assertEqual(cfg["polarity"], "light")
        for key in ("bg", "ink", "accent"):
            self.assertNotIn(cfg[key].lstrip("#").upper(), TAILWIND_BANNED_HEXES)
        self.assertGreaterEqual(wcag_contrast(cfg["ink"], cfg["bg"]), 12.0)
        self.assertGreaterEqual(wcag_contrast(cfg["accent"], cfg["bg"]), 7.0)
        self.assertIn("executive-navy", sr.ATMOSPHERE_TOKENS)
        self.assertIn("executive-navy", procedural_art._BUILTIN_PALETTES)

    def test_v49_stdlib_python_S_compatibility(self) -> None:
        code = (
            f"import sys; sys.path.insert(0, {str(SCRIPTS)!r}); "
            "import _diagram_layouts_v49, _recipes_v49, native_diagrams, scene_recipes; "
            "print(len(native_diagrams.DIAGRAM_KINDS), len(scene_recipes.RECIPE_CATALOG), "
            "'executive-navy' in scene_recipes.ATMOSPHERE_TOKENS)"
        )
        proc = subprocess.run([sys.executable, "-S", "-c", code], capture_output=True, text=True, timeout=15)
        self.assertEqual(proc.returncode, 0, proc.stderr)
        n_diag, n_rec, has_navy = proc.stdout.strip().split()
        self.assertGreaterEqual(int(n_diag), 13)
        self.assertGreaterEqual(int(n_rec), 16)
        self.assertEqual(has_navy, "True")

    def test_three_new_diagrams_svg_and_native_pptx_shapes(self) -> None:
        from pptx import Presentation
        from pptx.util import Inches
        import native_diagrams as nd
        from motion_kit.palette import CURATED_PALETTES, synthesize_oklch_theme

        preset = CURATED_PALETTES["executive-navy"]
        pal = synthesize_oklch_theme(preset["accent"], polarity=preset["polarity"], bg_hex=preset["bg"])

        specs = [
            {
                "id": "sh-1",
                "kind": "strategy_house",
                "box": [100, 230, 1140, 680],
                "highlight": 1,
                "roof": {"title": "成为全球工业智能底座第一品牌", "subtitle": "2026–2028 三年营收翻番"},
                "items": [
                    {"tag": "支柱 01", "title": "核心平台自研", "points": ["统一内核架构", "毫秒级调度"]},
                    {"tag": "支柱 02", "title": "行业头部突破", "points": ["覆盖 12 家五百强", "标杆项目复制"]},
                    {"tag": "支柱 03", "title": "全球生态伙伴", "points": ["开放 SDK 接口", "联合认证体系"]},
                ],
                "foundation": [
                    {"title": "统一数据与安全治理底座", "body": "零信任权限 · 全链路可观测"},
                    {"title": "工程师文化与激励机制", "body": "目标对齐 · 长期主义"},
                ],
            },
            {
                "id": "qd-1",
                "kind": "quadrant",
                "box": [100, 230, 1140, 680],
                "x_label": "技术成熟度与产品壁垒 →",
                "y_label": "↑ 商业价值与客户 ROI",
                "highlight_quadrant": "top_right",
                "items": [
                    {"title": "我方方案", "tag": "领跑", "x": 84, "y": 86, "highlight": True},
                    {"title": "国际巨头 A", "x": 72, "y": 54},
                    {"title": "传统厂商 B", "x": 42, "y": 38},
                    {"title": "开源拼接", "x": 28, "y": 24},
                ],
            },
            {
                "id": "hm-1",
                "kind": "harvey_matrix",
                "box": [100, 240, 1720, 600],
                "dimension_header": "关键能力评估",
                "columns": [
                    {"title": "我方方案", "subtitle": "全栈自研", "highlight": True},
                    {"title": "竞品 A", "subtitle": "闭源商业"},
                    {"title": "竞品 B", "subtitle": "传统外挂"},
                ],
                "items": [
                    {"dimension": "端到端延迟", "note": "P99", "scores": [100, 75, 25], "values": ["12ms", "45ms", "180ms"]},
                    {"dimension": "跨端可编辑", "scores": [100, 50, 0]},
                    {"dimension": "私有化安全", "scores": [100, 25, 75]},
                ],
            },
        ]

        prs = Presentation()
        prs.slide_width = Inches(13.333333)
        prs.slide_height = Inches(7.5)
        blank = prs.slide_layouts[6]

        for sp in specs:
            nd.validate_diagram_spec(sp)
            svg = nd.render_diagram_svg(sp, palette=pal)
            root = ET.fromstring(svg)
            self.assertTrue(root.tag.endswith("svg"))
            if sp["kind"] == "strategy_house":
                self.assertIn("<polygon", svg)
            if sp["kind"] == "harvey_matrix":
                self.assertIn("<path d=", svg)  # 矢量哈维球扇形

            slide = prs.slides.add_slide(blank)
            created = nd.add_native_diagram(slide, sp, 6350.0, 6350.0, palette=pal)
            self.assertGreaterEqual(len(created), 10)
            # 验证至少包含原生 <a:custGeom>（strategy_house 屋顶与 harvey_matrix 扇形）
            if sp["kind"] in ("strategy_house", "harvey_matrix"):
                xml_all = "".join(s._element.xml for s in created)
                self.assertIn("custGeom", xml_all)

        with tempfile.TemporaryDirectory() as tmp:
            out_pptx = Path(tmp) / "v49_diagrams.pptx"
            prs.save(str(out_pptx))
            self.assertTrue(out_pptx.is_file() and out_pptx.stat().st_size > 20_000)

    def test_three_new_recipes_scaffold_and_auto_harvey_diagram(self) -> None:
        import native_diagrams as nd
        import scene_recipes as sr

        for name in ("flagship-bento-grid", "mbb-executive-grid", "harvey-matrix-compare"):
            self.assertIn(name, sr.RECIPE_CATALOG)

        plan = {
            "title": "v4.9 五百强与国赛金奖视觉验证",
            "palette": "executive-navy",
            "slides": [
                {
                    "recipe": "mbb-executive-grid",
                    "title": "结构升级带动全年毛利率提升 4.2pp，现金流创历史新高",
                    "source": "2026 年度财务审定口径",
                    "metrics": [
                        {"label": "全年营收", "value": "¥48.6亿", "delta": "+24.1%"},
                        {"label": "经营利润率", "value": "21.8%", "delta": "+4.2pp"},
                    ],
                    "columns": [
                        {"title": "高毛利主业", "status": "lead", "metric": "61%", "points": ["核心产品占比跃升", "复购率达 94%"]},
                        {"title": "供应链提效", "status": "ok", "metric": "-14%", "points": ["交付周期压至 11 天"]},
                        {"title": "海外合规", "status": "warn", "metric": "2 项", "points": ["已完成双源替代验证"]},
                    ],
                },
                {
                    "recipe": "flagship-bento-grid",
                    "palette": "matte-graphite",
                    "title": "新一代全栈引擎：六维工程指标同步跃迁",
                    "badge": "实测基准 · 2026",
                    "hero": {
                        "kicker": "CORE ENGINE",
                        "value": "3.4×",
                        "title": "端到端吞吐跨越式提升",
                        "body": "重构计算图与零拷贝内存通道，重载延迟稳定在毫秒级。",
                        "sub_metrics": [
                            {"value": "12ms", "label": "P99 响应"},
                            {"value": "-42%", "label": "峰值功耗"},
                        ],
                    },
                    "cells": [
                        {"kicker": "VECTOR", "value": "100%", "label": "原生矢量可编辑", "desc": "零光栅化保真交付", "highlight": True},
                        {"kicker": "SPEED", "value": "14s", "label": "全量强门禁", "desc": "52 组并发自动化校验"},
                        {"kicker": "SECURITY", "value": "0 泄密", "label": "离线私有化", "desc": "纯标准库防炸弹解析"},
                        {"kicker": "WCAG", "value": "4.5+", "label": "真像素对比", "desc": "逐字实测清晰可读"},
                        {"kicker": "SCALE", "value": "21 套", "label": "策展色板", "desc": "杜绝廉价 AI 霓虹"},
                    ],
                },
                {
                    "recipe": "harvey-matrix-compare",
                    "title": "我方全栈方案在四项核心壁垒上形成跨代领先",
                    "takeaway": "同时实现原生矢量可编辑、毫秒级延迟与全离线安全，TCO 降低 62%。",
                    "source": "同硬件环境实测基准与公开技术白皮书",
                },
            ],
        }

        with tempfile.TemporaryDirectory() as tmp:
            res = sr.scaffold_deck(Path(tmp) / "deck", plan, overwrite=True)
            self.assertTrue(res["ok"])
            self.assertEqual(res["slides"], 3)
            deck_json = Path(tmp) / "deck" / "yf-deck.json"
            import json
            meta = json.loads(deck_json.read_text(encoding="utf-8"))
            # 第 3 页 harvey-matrix-compare 自动注入原生 harvey_matrix 图解规格
            s3_diags = meta["slides"][2].get("diagrams") or []
            self.assertEqual(len(s3_diags), 1)
            self.assertEqual(s3_diags[0]["kind"], "harvey_matrix")
            nd.validate_diagram_spec(s3_diags[0])
            s3_html = (Path(tmp) / "deck" / "web" / "slides" / "s03.html").read_text(encoding="utf-8")
            self.assertIn(f'data-yf-native-diagram="{s3_diags[0]["id"]}"', s3_html)
            self.assertIn("Source:", s3_html)

    def test_v490_version_and_entry_budget(self) -> None:
        import json

        pkg = json.loads((REPO / "package.json").read_text(encoding="utf-8"))
        ver_tuple = tuple(int(p) for p in pkg["version"].split(".")[:3])
        self.assertGreaterEqual(ver_tuple, (4, 9, 0))
        skill_b = (REPO / "SKILL.md").read_bytes()
        first_b = (REPO / "references" / "first-draft.md").read_bytes()
        self.assertNotIn(b"\r\n", skill_b)
        self.assertNotIn(b"\r\n", first_b)
        self.assertLessEqual(len(skill_b) + len(first_b), 5800)
        self.assertIn("21色板", skill_b.decode("utf-8"))


if __name__ == "__main__":
    unittest.main()
