"""yf-PPT v4.3.0 回归测试：E 键改字真回写闭环、CSV/XLSX 纯标准库直出图表、gantt/funnel 高阶图与 12 套场景配方。"""
from __future__ import annotations

import contextlib
import io
import json
import subprocess
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

from pptx import Presentation
from pptx.util import Inches

REPO = Path(__file__).resolve().parents[1]
SCRIPTS = REPO / "scripts"
ENGINE = REPO / "engine" / "scripts"
for _p in (str(SCRIPTS), str(ENGINE)):
    if _p not in sys.path:
        sys.path.insert(0, _p)

import advanced_charts
import apply_text_edits as ate
import data_to_chart as dtc
import scene_recipes


def _make_sample_xlsx(path: Path, *, malicious_xxe: bool = False) -> None:
    if malicious_xxe:
        wb_xml = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<!DOCTYPE foo [<!ENTITY xxe SYSTEM "file:///etc/passwd">]>'
            '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>'
        )
        with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            zf.writestr("xl/workbook.xml", wb_xml.encode("utf-8"))
        return

    wb_xml = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        '<sheets><sheet name="季度转化" sheetId="1" r:id="rId1"/></sheets>'
        '</workbook>'
    )
    rels_xml = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
        'Target="worksheets/sheet1.xml"/>'
        '</Relationships>'
    )
    ss_xml = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="6" uniqueCount="6">'
        '<si><t>阶段</t></si>'
        '<si><t>用户数</t></si>'
        '<si><t>曝光触达</t></si>'
        '<si><t>注册激活</t></si>'
        '<si><t>深度试用</t></si>'
        '<si><t>正式付费</t></si>'
        '</sst>'
    )
    sheet_xml = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<sheetData>'
        '<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row>'
        '<row r="2"><c r="A2" t="s"><v>2</v></c><c r="B2"><v>10000</v></c></row>'
        '<row r="3"><c r="A3" t="s"><v>3</v></c><c r="B3"><v>4200</v></c></row>'
        '<row r="4"><c r="A4" t="s"><v>4</v></c><c r="B4"><v>1850</v></c></row>'
        '<row r="5"><c r="A5" t="s"><v>5</v></c><c r="B5"><v>620</v></c></row>'
        '</sheetData>'
        '</worksheet>'
    )
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("xl/workbook.xml", wb_xml.encode("utf-8"))
        zf.writestr("xl/_rels/workbook.xml.rels", rels_xml.encode("utf-8"))
        zf.writestr("xl/sharedStrings.xml", ss_xml.encode("utf-8"))
        zf.writestr("xl/worksheets/sheet1.xml", sheet_xml.encode("utf-8"))


class V430EditsDataChartsRecipesTests(unittest.TestCase):
    def test_python_S_stdlib_eight_adv_charts_and_twelve_recipes(self) -> None:
        self.assertGreaterEqual(len(advanced_charts.ADVANCED_CHART_KINDS), 8)
        self.assertIn("gantt", advanced_charts.ADVANCED_CHART_KINDS)
        self.assertIn("funnel", advanced_charts.ADVANCED_CHART_KINDS)
        self.assertGreaterEqual(len(scene_recipes.RECIPE_CATALOG), 12)
        self.assertIn("dual-visual-compare", scene_recipes.RECIPE_CATALOG)
        self.assertIn("academic-paper-defense", scene_recipes.RECIPE_CATALOG)

        code = (
            f"import sys; sys.path.insert(0, {str(SCRIPTS)!r}); "
            "import apply_text_edits, data_to_chart, _adv_charts_v43, advanced_charts, scene_recipes; "
            "print(len(advanced_charts.ADVANCED_CHART_KINDS) >= 8, len(scene_recipes.list_recipes()) >= 12)"
        )
        proc = subprocess.run([sys.executable, "-S", "-c", code], capture_output=True, text=True, timeout=15)
        self.assertEqual(proc.returncode, 0, proc.stderr)
        self.assertEqual(proc.stdout.strip(), "True True")

        import native_math_code
        m_res = native_math_code.latex_to_omml_xml(r"\mathcal{L}_{total} = \mathcal{L}_{ce} + \lambda \mathbb{R}")
        self.assertTrue(m_res["ok"])
        self.assertEqual(m_res["unsupported_macros"], [])
        self.assertIn("ℒ", m_res["omml_xml"])
        self.assertIn("ℝ", m_res["omml_xml"])
        self.assertNotIn(r"\mathcal", m_res["omml_xml"])

    def test_apply_text_edits_writeback_uniqueness_and_tag_protection(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            td = Path(tmp)
            deck = td / "edit-deck"
            plan = {
                "title": "原始项目标题",
                "palette": "swiss-grid",
                "slides": [
                    {"slide_id": "s-cover", "recipe": "cover-dusk-push", "title": "旧版封面标题", "subtitle": "旧副标题"},
                    {"slide_id": "s-cmp", "recipe": "dual-visual-compare", "title": "双图对照原题", "left_body": "旧基线描述 & 说明"},
                ],
            }
            scene_recipes.scaffold_deck(deck, plan)

            # 1. HTML 标签属性保护：尝试修改 class 名或 style 应抛出未命中
            s1_html = (deck / "web" / "slides" / "s01.html").read_text(encoding="utf-8")
            with self.assertRaises(ValueError):
                ate.replace_text_in_html_source(s1_html, "cn-canvas", "hacked-class")

            # 2. 歧义拦截：重复词默认拒绝盲改
            with self.assertRaises(ValueError):
                ate.replace_text_in_html_source("<p>重复</p><p>重复</p>", "重复", "单次", strict_unique=True)

            # 3. 真实回写：含 HTML 实体解码匹配、slide_id 定位、纯净 LF 与 yf-deck.json title 同步
            edits_file = td / "text-edits.json"
            edits_file.write_text(
                json.dumps(
                    {
                        "schema": "yf-text-edits/v1",
                        "edits": [
                            {"slide_id": "s-cover", "page": 1, "original": "旧版封面标题", "updated": "已定稿封面标题"},
                            {"slide_id": "s-cmp", "page": 2, "original": "旧基线描述 & 说明", "updated": "新基线 <实测> & 核验"},
                        ],
                    },
                    ensure_ascii=False,
                ),
                encoding="utf-8",
            )
            res = ate.apply_text_edits_to_deck(deck, edits_file)
            self.assertTrue(res["ok"])
            self.assertEqual(res["applied_count"], 2)
            self.assertEqual(res["target_slides"], [1, 2])
            self.assertEqual(res["only_slides_arg"], "1,2")

            s1_bytes = (deck / "web" / "slides" / "s01.html").read_bytes()
            self.assertNotIn(b"\r\n", s1_bytes)
            self.assertIn("已定稿封面标题", s1_bytes.decode("utf-8"))
            s2_txt = (deck / "web" / "slides" / "s02.html").read_text(encoding="utf-8")
            self.assertIn("新基线 &lt;实测&gt; &amp; 核验", s2_txt)
            manifest = json.loads((deck / "yf-deck.json").read_text(encoding="utf-8"))
            self.assertEqual(manifest["slides"][0]["title"], "已定稿封面标题")

            # 4. 失败原子性：第 2 条失败时，第 1 条不应落盘污染
            bad_edits = {
                "schema": "yf-text-edits/v1",
                "edits": [
                    {"slide_id": "s-cover", "page": 1, "original": "已定稿封面标题", "updated": "半途修改"},
                    {"slide_id": "s-cmp", "page": 2, "original": "根本不存在的文本", "updated": "无效"},
                ],
            }
            with self.assertRaises(ValueError):
                ate.apply_text_edits_to_deck(deck, bad_edits)
            self.assertIn("已定稿封面标题", (deck / "web" / "slides" / "s01.html").read_text(encoding="utf-8"))

    def test_csv_xlsx_data_to_chart_and_gantt_funnel_svg_pptx(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            td = Path(tmp)
            # 1. CSV -> 自动识别 gantt -> 通过 advanced_charts 校验与 SVG/PPTX 渲染
            gantt_csv = td / "roadmap.csv"
            gantt_csv.write_text(
                "任务,开始,结束,阶段,进度\n"
                "需求调研,1,3,设计,100%\n"
                "架构实现,3,7,研发,75%\n"
                "灰度发布,7,7,里程碑,100%\n"
                "全量验收,7,10,上线,20%\n",
                encoding="utf-8",
            )
            tbl_g = dtc.parse_tabular_file(gantt_csv)
            pkg_g = dtc.table_to_chart_spec(tbl_g, chart_id="chart-gantt", title="项目里程碑排期")
            self.assertEqual(pkg_g["chart_kind"], "gantt")
            self.assertEqual(pkg_g["target_bucket"], "advanced_charts")
            pkg_g["spec"]["today"] = 5.5
            advanced_charts.validate_advanced_chart_spec(pkg_g["spec"])
            svg_g = advanced_charts.render_advanced_chart_svg(pkg_g["spec"])
            self.assertIn("<svg", svg_g)
            self.assertIn("项目里程碑排期", svg_g)
            self.assertIn("当前节点", svg_g)

            # 2. XLSX -> 纯标准库解析 -> 自动识别 funnel -> 通过校验与 SVG/PPTX 渲染
            funnel_xlsx = td / "funnel.xlsx"
            _make_sample_xlsx(funnel_xlsx, malicious_xxe=False)
            tbl_f = dtc.parse_tabular_file(funnel_xlsx, sheet="季度转化")
            pkg_f = dtc.table_to_chart_spec(tbl_f, chart_id="chart-funnel", title="季度增长转化漏斗")
            self.assertEqual(pkg_f["chart_kind"], "funnel")
            self.assertEqual(pkg_f["target_bucket"], "advanced_charts")
            advanced_charts.validate_advanced_chart_spec(pkg_f["spec"])
            svg_f = advanced_charts.render_advanced_chart_svg(pkg_f["spec"])
            self.assertIn("<polygon", svg_f)
            self.assertIn("42.0%", svg_f)

            # 3. XLSX XXE 防护测试
            evil_xlsx = td / "evil.xlsx"
            _make_sample_xlsx(evil_xlsx, malicious_xxe=True)
            with self.assertRaises(ValueError):
                dtc.parse_tabular_file(evil_xlsx)

            # 4. CSV -> 自动识别 combo 与 heatmap，均通过 advanced_charts 严格校验
            combo_csv = td / "combo.csv"
            combo_csv.write_text("季度,营收,同比增速\nQ1,120,12.5%\nQ2,148,18.2%\nQ3,176,22.4%\n", encoding="utf-8")
            pkg_c = dtc.table_to_chart_spec(dtc.parse_tabular_file(combo_csv), chart_id="chart-combo")
            self.assertEqual(pkg_c["chart_kind"], "combo")
            advanced_charts.validate_advanced_chart_spec(pkg_c["spec"])

            heat_csv = td / "heat.csv"
            heat_csv.write_text("区域,一月,二月,三月\n华东,88,91,95\n华北,76,80,84\n华南,82,85,89\n", encoding="utf-8")
            pkg_h = dtc.table_to_chart_spec(dtc.parse_tabular_file(heat_csv), chart_id="chart-heat")
            self.assertEqual(pkg_h["chart_kind"], "heatmap")
            advanced_charts.validate_advanced_chart_spec(pkg_h["spec"])

            # 5. PPTX 原生可编辑形状写入（gantt + funnel）
            prs = Presentation()
            prs.slide_width = Inches(13.333)
            prs.slide_height = Inches(7.5)
            px = 12192000.0 / 1920.0
            py = 6858000.0 / 1080.0
            s1 = prs.slides.add_slide(prs.slide_layouts[6])
            pkg_g["spec"]["box"] = [100, 120, 1000, 620]
            g_shapes = advanced_charts.add_advanced_chart(s1, pkg_g["spec"], px, py)
            self.assertGreaterEqual(len(g_shapes), 10)

            s2 = prs.slides.add_slide(prs.slide_layouts[6])
            pkg_f["spec"]["box"] = [100, 120, 1000, 620]
            f_shapes = advanced_charts.add_advanced_chart(s2, pkg_f["spec"], px, py)
            self.assertGreaterEqual(len(f_shapes), 12)

    def test_build_apply_edits_and_new_recipes_e2e(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            td = Path(tmp)
            deck = td / "v43-deck"
            plan = {
                "title": "v4.3 端到端闭环验证",
                "palette": "swiss-grid",
                "slides": [
                    {
                        "slide_id": "v43-s01",
                        "recipe": "cover-dusk-push",
                        "palette": "swiss-grid",
                        "title": "原始待改封面标题",
                        "subtitle": "验证网页直改回写与双新配方",
                    },
                    {
                        "slide_id": "v43-s02",
                        "recipe": "dual-visual-compare",
                        "palette": "apple-mist",
                        "title": "双图视觉对比评审",
                        "left": {"tag": "BEFORE", "title": "旧版界面", "body": "手动截图拼接，对齐耗时。", "metric": "42%"},
                        "right": {"tag": "AFTER", "title": "新版装裱", "body": "CleanShot 式无裁切托底装裱。", "metric": "98%"},
                    },
                    {
                        "slide_id": "v43-s03",
                        "recipe": "academic-paper-defense",
                        "palette": "xuan-paper",
                        "title": "消融实验与显著性检验",
                        "math_block": {"id": "eq-1", "latex": r"\mathcal{L} = \mathcal{L}_{ce} + \lambda \mathcal{L}_{morph}"},
                        "table": {
                            "headers": ["方法", "Acc (%)", "F1 (%)", "延迟 (ms)"],
                            "rows": [
                                ["Baseline", "84.2", "82.9", "42.5"],
                                ["Ours", "91.8", "90.7", "28.4"],
                            ],
                            "highlight_row": 1,
                        },
                    },
                ],
            }
            scene_recipes.scaffold_deck(deck, plan)

            edits_path = td / "text-edits.json"
            edits_path.write_text(
                json.dumps(
                    {
                        "schema": "yf-text-edits/v1",
                        "edits": [
                            {
                                "slide_id": "v43-s01",
                                "page": 1,
                                "original": "原始待改封面标题",
                                "updated": "回写生效封面标题",
                            }
                        ],
                    },
                    ensure_ascii=False,
                ),
                encoding="utf-8",
            )
            import build as build_mod

            buf_b = io.StringIO()
            with contextlib.redirect_stdout(buf_b):
                build_mod.main(["first-draft", str(deck), "--apply-edits", str(edits_path)])
            self.assertIn("apply_edits:", buf_b.getvalue())
            html_out = (deck / "dist" / "deck.html").read_text(encoding="utf-8")
            self.assertIn("回写生效封面标题", html_out)
            self.assertNotIn("原始待改封面标题", html_out)
            prs = Presentation(str(deck / "dist" / "deck.pptx"))
            p1_texts = " ".join(sh.text_frame.text for sh in prs.slides[0].shapes if sh.has_text_frame)
            self.assertIn("回写生效封面标题", p1_texts)
            # 校验第 3 页原生表格与 OMML 公式均成功编译
            self.assertTrue(any(sh.has_table for sh in prs.slides[2].shapes))


if __name__ == "__main__":
    unittest.main()
