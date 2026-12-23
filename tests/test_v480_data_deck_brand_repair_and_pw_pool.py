"""yf-PPT v4.8.0 回归测试：多 Sheet Excel/CSV 一键整稿 data_deck、品牌审计自动收敛闭环、data-focus 列表兼容与 Playwright 并发限流。"""
from __future__ import annotations

import json
import subprocess
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

REPO = Path(__file__).resolve().parents[1]
SCRIPTS = REPO / "scripts"
TESTS_DIR = REPO / "tests"
for _p in (str(SCRIPTS), str(TESTS_DIR)):
    if _p not in sys.path:
        sys.path.insert(0, _p)


def _make_multi_sheet_xlsx(path: Path, sheets: list[tuple[str, list[list[str | int | float]]]]) -> None:
    """纯标准库构造合法多 Sheet .xlsx 工作簿（零 openpyxl 依赖）。"""
    shared: list[str] = []
    shared_idx: dict[str, int] = {}

    def _sidx(txt: str) -> int:
        if txt not in shared_idx:
            shared_idx[txt] = len(shared)
            shared.append(txt)
        return shared_idx[txt]

    def _col_name(c: int) -> str:
        res = ""
        n = c + 1
        while n > 0:
            n, rem = divmod(n - 1, 26)
            res = chr(65 + rem) + res
        return res

    sheet_xmls: list[tuple[str, str]] = []
    wb_sheet_nodes: list[str] = []
    rel_nodes: list[str] = []

    for idx, (s_name, rows) in enumerate(sheets, 1):
        rid = f"rId{idx}"
        wb_sheet_nodes.append(f'<sheet name="{s_name}" sheetId="{idx}" r:id="{rid}"/>')
        rel_nodes.append(
            f'<Relationship Id="{rid}" '
            f'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
            f'Target="worksheets/sheet{idx}.xml"/>'
        )
        row_xmls: list[str] = []
        for r_i, row in enumerate(rows, 1):
            cells: list[str] = []
            for c_i, val in enumerate(row):
                ref = f"{_col_name(c_i)}{r_i}"
                if isinstance(val, (int, float)) and not isinstance(val, bool):
                    cells.append(f'<c r="{ref}"><v>{val}</v></c>')
                else:
                    si = _sidx(str(val))
                    cells.append(f'<c r="{ref}" t="s"><v>{si}</v></c>')
            row_xmls.append(f'<row r="{r_i}">{"".join(cells)}</row>')
        ws_xml = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            f'<sheetData>{"".join(row_xmls)}</sheetData></worksheet>'
        )
        sheet_xmls.append((f"xl/worksheets/sheet{idx}.xml", ws_xml))

    wb_xml = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f'<sheets>{"".join(wb_sheet_nodes)}</sheets></workbook>'
    )
    rels_xml = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        f'{"".join(rel_nodes)}</Relationships>'
    )
    ss_items = "".join(f"<si><t>{s}</t></si>" for s in shared)
    ss_xml = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        f'<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="{len(shared)}" uniqueCount="{len(shared)}">'
        f"{ss_items}</sst>"
    )
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("xl/workbook.xml", wb_xml.encode("utf-8"))
        zf.writestr("xl/_rels/workbook.xml.rels", rels_xml.encode("utf-8"))
        zf.writestr("xl/sharedStrings.xml", ss_xml.encode("utf-8"))
        for fname, content in sheet_xmls:
            zf.writestr(fname, content.encode("utf-8"))


class V480DataDeckBrandRepairAndPwPoolTests(unittest.TestCase):
    def test_python_S_pure_stdlib_data_deck_and_brand_repair(self) -> None:
        code = (
            f"import sys; sys.path.insert(0, {str(SCRIPTS)!r}); "
            "import data_deck as dd, auto_repair as ar, scene_recipes as sr; "
            "print(dd.SCHEMA_VERSION, callable(dd.build_data_deck), callable(ar.repair_brand_compliance_html))"
        )
        proc = subprocess.run([sys.executable, "-S", "-c", code], capture_output=True, text=True, timeout=15)
        self.assertEqual(proc.returncode, 0, proc.stderr)
        self.assertEqual(proc.stdout.strip(), "yf-data-deck/v1 True True")

    def test_multi_sheet_xlsx_and_csv_dir_to_full_deck(self) -> None:
        import build
        import data_deck as dd

        with tempfile.TemporaryDirectory() as tmp:
            td = Path(tmp)
            wb = td / "年度经营数据包.xlsx"
            _make_multi_sheet_xlsx(
                wb,
                [
                    (
                        "算力资金流向",
                        [
                            ["来源", "去向", "金额"],
                            ["研发预算", "基座训练", 48],
                            ["研发预算", "推理加速", 32],
                            ["基座训练", "行业模型", 30],
                            ["基座训练", "开源生态", 18],
                            ["推理加速", "行业模型", 22],
                            ["推理加速", "边缘部署", 10],
                        ],
                    ),
                    (
                        "模型六维基准",
                        [
                            ["能力维度", "新内核", "旧基线"],
                            ["推理深度", 94, 76],
                            ["代码工程", 92, 74],
                            ["视觉理解", 91, 68],
                            ["响应时延", 86, 74],
                            ["成本效率", 85, 80],
                        ],
                    ),
                    (
                        "季度增长趋势",
                        [
                            ["季度", "营收", "同比增速"],
                            ["Q1", 120, "14%"],
                            ["Q2", 148, "19%"],
                            ["Q3", 176, "24%"],
                            ["Q4", 215, "29%"],
                        ],
                    ),
                ],
            )

            deck_dir = td / "deck-out"
            build.main(["data-deck", str(deck_dir), "--data", str(wb), "--atmosphere", "matte-graphite", "--overwrite"])
            manifest = json.loads((deck_dir / "yf-deck.json").read_text(encoding="utf-8"))
            # 1 封面 + 3 数据页 + 1 行动收尾 = 5 页
            self.assertEqual(len(manifest["slides"]), 5)
            kinds = [
                (sl.get("advanced_charts") or sl.get("charts") or [{}])[0].get("type")
                for sl in manifest["slides"][1:4]
            ]
            self.assertEqual(kinds, ["sankey", "radar", "combo"])
            self.assertTrue((deck_dir / "web" / "slides" / "s02.html").is_file())
            self.assertIn("data-yf-advanced-chart", (deck_dir / "web" / "slides" / "s02.html").read_text(encoding="utf-8"))

            # 验证多 CSV 目录入口
            csv_dir = td / "csvs"
            csv_dir.mkdir()
            (csv_dir / "01_funnel.csv").write_text("阶段,用户数\n曝光,10000\n注册,4200\n付费,860\n", encoding="utf-8")
            (csv_dir / "02_gantt.csv").write_text("任务,开始,结束,进度\n架构设计,0,3,100%\n压测发布,3,7,65%\n", encoding="utf-8")
            plan_csv = dd.build_data_deck_plan(csv_dir, title="目录数据测试")
            self.assertEqual(len(plan_csv["slides"]), 4)
            self.assertEqual([t["chart_kind"] for t in plan_csv["table_summaries"]], ["funnel", "gantt"])

    def test_auto_repair_brand_compliance_convergence_and_idempotency(self) -> None:
        import auto_repair as ar

        with tempfile.TemporaryDirectory() as tmp:
            td = Path(tmp)
            slides_dir = td / "web" / "slides"
            slides_dir.mkdir(parents=True)
            s01 = slides_dir / "s01.html"
            s01.write_text(
                '<!-- slide: {"slide_number": 1, "bg": "#141414"} -->\n'
                '<section class="slide">\n'
                '  <div style="position:absolute;left:100px;top:240px;font-family:\'Comic Sans MS\', sans-serif;color:#FF00E6;font-size:20px;">正文不改</div>\n'
                '  <div class="footer" style="position:absolute;left:100px;top:1010px;font-size:22px;">页脚保留</div>\n'
                '  <script>var keep = "#FF00E6 Comic Sans MS";</script>\n'
                '</section>\n',
                encoding="utf-8",
            )
            spec_p = td / "brand-spec.json"
            spec_p.write_text(
                json.dumps({"allowed_fonts": ["Noto Sans SC", "Inter"], "brand_colors": ["#141414", "#002FA7"], "min_body_pt": 14.0}),
                encoding="utf-8",
            )
            audit_p = td / "brand-audit.json"
            audit_p.write_text(
                json.dumps({
                    "schema": "yf-brand-audit/v1",
                    "violations": [
                        {"slide": 1, "rule": "unauthorized_font", "severity": "error", "detail": "使用未授权字体 'Comic Sans MS'。", "suggestion": "将字体替换为企业授权字族 Noto Sans SC。"},
                        {"slide": 1, "rule": "off_brand_color", "severity": "warning", "detail": "检测到非品牌色 #FF00E6（距最近品牌色 #002FA7）。", "suggestion": "建议收敛替换为品牌色 #002FA7。"},
                        {"slide": 1, "rule": "font_size_below_min", "severity": "error", "detail": "字号 10.0pt 低于红线 14.0pt。", "suggestion": "放大至 >= 14pt。"},
                        {"slide": 1, "rule": "logo_zone_intrusion", "severity": "error", "detail": "侵入 LOGO 保留区。", "suggestion": "人工移开。"},
                    ],
                }),
                encoding="utf-8",
            )

            res1 = ar.repair_deck(td, brand_audit_path=audit_p, brand_spec_path=spec_p, dry_run=False)
            self.assertEqual(res1["repaired_slides"], [1])
            self.assertEqual(res1["summary"]["brand-compliance"], 1)
            self.assertEqual(res1["skipped_manual_count"], 1)

            after = s01.read_text(encoding="utf-8")
            self.assertIn("Noto Sans SC", after)
            self.assertIn("#002FA7", after)
            self.assertIn("font-size:28px", after)
            # 页脚 22px 与 <script> 严禁误改
            self.assertIn('top:1010px;font-size:22px;', after)
            self.assertIn('var keep = "#FF00E6 Comic Sans MS";', after)

            # 二次执行必须 100% 幂等（0 改动）
            res2 = ar.repair_deck(td, brand_audit_path=audit_p, brand_spec_path=spec_p, dry_run=False)
            self.assertEqual(res2["applied_count"], 0)

    def test_data_focus_plural_charts_and_points_sugar(self) -> None:
        import scene_recipes as sr

        adv_spec = {
            "id": "sk-sugar",
            "type": "sankey",
            "links": [{"source": "A", "target": "B", "value": 10}],
        }
        html_out, meta = sr.render_recipe_slide(
            "data-focus",
            {
                "title": "列表参数糖衣测试",
                "atmosphere": "apple-mist",
                "points": ["核心结论：已自动兼容 points 简写", "次要结论：零重复登记"],
                "advanced_charts": [adv_spec],
            },
            page=2,
            total=4,
            deck_meta={"title": "Demo"},
        )
        self.assertIn('data-yf-advanced-chart="sk-sugar"', html_out)
        self.assertIn("核心结论", html_out)
        self.assertEqual(meta["palette"], "apple-mist")
        self.assertEqual(len(meta["advanced_charts"]), 1)

    def test_run_all_pw_workers_and_version_budget_v480(self) -> None:
        import run_all

        self.assertIn("test_v480_data_deck_brand_repair_and_pw_pool", run_all.REQUIRED_TEST_GROUPS)
        self.assertTrue(hasattr(run_all, "_run_job"))
        pkg = json.loads((REPO / "package.json").read_text(encoding="utf-8"))
        ver_tuple = tuple(int(p) for p in pkg["version"].split(".")[:3])
        self.assertGreaterEqual(ver_tuple, (4, 8, 0))
        skill_b = (REPO / "SKILL.md").read_bytes()
        first_b = (REPO / "references" / "first-draft.md").read_bytes()
        self.assertNotIn(b"\r\n", skill_b)
        self.assertNotIn(b"\r\n", first_b)
        self.assertLessEqual(len(skill_b) + len(first_b), 5800)


if __name__ == "__main__":
    unittest.main()
