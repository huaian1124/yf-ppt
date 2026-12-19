"""yf-PPT v4.2.0 回归测试：--pdf 三格式导出、多源长文档直入、瑞士网格双配方与 JSON 无损占位符直填。"""
from __future__ import annotations

import json
import re
import subprocess
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

REPO = Path(__file__).resolve().parents[1]
SCRIPTS = REPO / "scripts"
ENGINE = REPO / "engine" / "scripts"
for _p in (str(SCRIPTS), str(ENGINE)):
    if _p not in sys.path:
        sys.path.insert(0, _p)

import fill_pptx_placeholders as fpp
import ingest_doc
import scene_recipes
from motion_kit import palette


def _make_sample_docx(path: Path, *, malicious_xxe: bool = False) -> None:
    if malicious_xxe:
        doc_xml = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<!DOCTYPE foo [<!ENTITY xxe SYSTEM "file:///etc/passwd">]>'
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:body><w:p><w:r><w:t>&xxe;</w:t></w:r></w:p></w:body></w:document>'
        )
    else:
        doc_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:body>'
            '<w:p><w:pPr><w:pStyle w:val="Title"/></w:pPr><w:r><w:t>季度研发效能复盘</w:t></w:r></w:p>'
            '<w:p><w:pPr><w:pStyle w:val="Subtitle"/></w:pPr><w:r><w:t>自动化门禁与架构解耦双轮驱动</w:t></w:r></w:p>'
            '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>核心指标突破</w:t></w:r></w:p>'
            '<w:p><w:r><w:t>构建耗时下降：全量门禁耗时缩短 62.5%，平均稳定在 8 秒内。</w:t></w:r></w:p>'
            '<w:p><w:r><w:t>发布吞吐提升：季度稳定交付 3.4x 版本迭代，零线上回滚。</w:t></w:r></w:p>'
            '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>架构演进对比</w:t></w:r></w:p>'
            '<w:tbl>'
            '<w:tr><w:tc><w:p><w:r><w:t>模块</w:t></w:r></w:p></w:tc>'
            '<w:tc><w:p><w:r><w:t>改造前</w:t></w:r></w:p></w:tc>'
            '<w:tc><w:p><w:r><w:t>改造后</w:t></w:r></w:p></w:tc></w:tr>'
            '<w:tr><w:tc><w:p><w:r><w:t>网页外壳</w:t></w:r></w:p></w:tc>'
            '<w:tc><w:p><w:r><w:t>内嵌字符串</w:t></w:r></w:p></w:tc>'
            '<w:tc><w:p><w:r><w:t>独立 CSS/JS</w:t></w:r></w:p></w:tc></w:tr>'
            '<w:tr><w:tc><w:p><w:r><w:t>多源导入</w:t></w:r></w:p></w:tc>'
            '<w:tc><w:p><w:r><w:t>人工整理</w:t></w:r></w:p></w:tc>'
            '<w:tc><w:p><w:r><w:t>一键生成</w:t></w:r></w:p></w:tc></w:tr>'
            '</w:tbl>'
            '</w:body></w:document>'
        )
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("word/document.xml", doc_xml.encode("utf-8"))


class V420PdfIngestSwissPlaceholdersTests(unittest.TestCase):
    def test_python_S_stdlib_and_ten_recipes_five_atmospheres(self) -> None:
        self.assertGreaterEqual(len(palette.CURATED_PALETTES), 19)
        self.assertIn("swiss-grid", palette.CURATED_PALETTES)
        cfg = palette.CURATED_PALETTES["swiss-grid"]
        self.assertGreaterEqual(palette.wcag_contrast(cfg["ink"], cfg["bg"]), 7.0)
        self.assertGreaterEqual(palette.wcag_contrast(cfg["accent"], cfg["bg"]), 4.5)
        pal = palette.build_aesthetic_palette(cfg["accent"], cfg["polarity"], cfg["bg"])
        all_hex = [
            cfg["bg"], cfg["ink"], cfg["accent"], pal["shadow_tint"],
            pal["semantic"]["accent_fill"], pal["semantic"]["accent_text"],
            *pal["accent_scale"].values(), *pal["neutral_scale"].values(), *pal["chart_series"],
        ]
        self.assertEqual(palette.detect_tailwind_hexes(all_hex), [])

        self.assertEqual(len(scene_recipes.RECIPE_CATALOG), 10)
        self.assertIn("swiss-data-poster", scene_recipes.RECIPE_CATALOG)
        self.assertIn("swiss-split-grid", scene_recipes.RECIPE_CATALOG)
        self.assertEqual(len(scene_recipes.ATMOSPHERE_TOKENS), 5)
        self.assertIn("swiss-grid", scene_recipes.ATMOSPHERE_TOKENS)

        code = (
            f"import sys; sys.path.insert(0, {str(SCRIPTS)!r}); "
            "import ingest_doc, fill_pptx_placeholders, scene_recipes as sr; "
            "print(len(sr.list_recipes()), len(sr.ATMOSPHERE_TOKENS), "
            "hasattr(ingest_doc, 'ingest_document_to_deck'), "
            "hasattr(fill_pptx_placeholders, 'fill_pptx_placeholders'))"
        )
        proc = subprocess.run([sys.executable, "-S", "-c", code], capture_output=True, text=True, timeout=15)
        self.assertEqual(proc.returncode, 0, proc.stderr)
        self.assertEqual(proc.stdout.strip(), "10 5 True True")

    def test_ingest_markdown_and_docx_with_security_guards(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            td = Path(tmp)
            md_path = td / "brief.md"
            md_path.write_text(
                "# 2026 企业级 AI 交付平台升级方案\n"
                "围绕多源文档导入、瑞士网格版式与三格式自动发布构建闭环。\n\n"
                "## 背景痛点与现状\n"
                "- 人工整理耗时：从长文档拆解到成品演示平均耗时 4.5 小时。\n"
                "- 交付格式割裂：需要分别维护 PPTX、离线网页与印刷级 PDF。\n\n"
                "## 核心性能指标\n"
                "- 首稿生成达标率提升至 98.6%，较基线缩短 65% 排版时间。\n"
                "- 全量强门禁测试耗时控制在 9.2s，保障 3.8x 版本交付效率。\n\n"
                "## 架构方案对比\n"
                "| 维度 | 传统流程 | 新一代架构 |\n"
                "| --- | --- | --- |\n"
                "| 文档输入 | 手动复制 | Markdown/DOCX 直入 |\n"
                "| 交付产物 | 单一 PPTX | PPTX+HTML+PDF 三合一 |\n"
                "| 模板修改 | 重建母版 | JSON 原位无损直填 |\n\n"
                "## 下一步落地计划\n"
                "- 行动一：本月完成瑞士网格模板在技术评审组的试点落地。\n"
                "- 行动二：下季度打通企业知识库自动导出三格式周报。\n",
                encoding="utf-8",
            )
            doc_md = ingest_doc.extract_document_sections(md_path)
            self.assertEqual(doc_md["title"], "2026 企业级 AI 交付平台升级方案")
            self.assertGreaterEqual(len(doc_md["sections"]), 4)
            # 确认年份 2026 不被误提为业务量化指标
            all_vals = [m["value"] for s in doc_md["sections"] for m in s["metrics"]]
            self.assertNotIn("2026", all_vals)
            self.assertTrue(any("98.6%" in v for v in all_vals))

            plan_swiss = ingest_doc.build_plan_from_document(doc_md, max_slides=6, atmosphere="swiss-grid")
            recipes = [s["recipe"] for s in plan_swiss["slides"]]
            self.assertEqual(recipes[0], "cover-dusk-push")
            self.assertEqual(recipes[1], "editorial-push")
            self.assertEqual(recipes[-1], "finale-fade")
            self.assertTrue(any(r in ("swiss-data-poster", "swiss-split-grid") for r in recipes))
            for idx in range(1, len(recipes)):
                self.assertNotEqual(recipes[idx], recipes[idx - 1], f"相邻页配方重复: {recipes}")

            # 合法 DOCX 解析测试（纯标准库）
            docx_path = td / "report.docx"
            _make_sample_docx(docx_path, malicious_xxe=False)
            doc_dx = ingest_doc.extract_document_sections(docx_path)
            self.assertEqual(doc_dx["title"], "季度研发效能复盘")
            self.assertEqual(doc_dx["subtitle"], "自动化门禁与架构解耦双轮驱动")
            self.assertGreaterEqual(sum(len(s["tables"]) for s in doc_dx["sections"]), 1)

            # XXE 防护测试
            xxe_path = td / "evil.docx"
            _make_sample_docx(xxe_path, malicious_xxe=True)
            with self.assertRaises(ValueError):
                ingest_doc.extract_document_sections(xxe_path)

    def test_fill_pptx_placeholders_lossless_and_guards(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            td = Path(tmp)
            src = td / "template.pptx"
            out = td / "filled.pptx"

            prs = Presentation()
            prs.slide_width = Inches(13.333)
            prs.slide_height = Inches(7.5)
            slide1 = prs.slides.add_slide(prs.slide_layouts[1])
            slide1.shapes.title.text = "原始标题"
            r0 = slide1.shapes.title.text_frame.paragraphs[0].runs[0]
            r0.font.size = Pt(36)
            r0.font.bold = True
            r0.font.color.rgb = RGBColor(0x00, 0x2F, 0xA7)
            ea = etree.SubElement(r0._r.get_or_add_rPr(), qn("a:ea"))
            ea.set("typeface", "Noto Sans SC")

            body_ph = slide1.placeholders[1]
            body_ph.text = "旧第一行\n旧第二行"
            # 添加无文本装饰竖条，验证 inspect_pptx_slots 自动跳过，不抢占文本槽位
            deco_bar = slide1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.2), Inches(0.2), Inches(0.08), Inches(4.0))
            deco_bar.fill.solid()
            deco_bar.fill.fore_color.rgb = RGBColor(0x00, 0x2F, 0xA7)
            # 注入自定义 <p:timing> 动画节点，验证直填后不被破坏
            timing_xml = (
                '<p:timing xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
                '<p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"/></p:par></p:tnLst>'
                '</p:timing>'
            )
            slide1._element.append(parse_xml(timing_xml))

            # 添加隐藏幻灯片，验证 inspect/fill 跳过隐藏页
            slide2 = prs.slides.add_slide(prs.slide_layouts[1])
            slide2.shapes.title.text = "隐藏页不应出现"
            slide2._element.set("show", "0")
            prs.save(str(src))

            info = fpp.inspect_pptx_slots(src)
            self.assertEqual(info["schema"], "yf-pptx-slots/v1")
            self.assertEqual(info["slide_count"], 1)
            slot_ids = [s["slot_id"] for s in info["slides"][0]["slots"]]
            self.assertIn("s01_ph0", slot_ids)
            self.assertIn("s01_ph1", slot_ids)
            self.assertEqual(len(slot_ids), 2, f"空装饰矩形不应被收集为文本槽位: {slot_ids}")

            # 严禁覆盖源文件
            with self.assertRaises(ValueError):
                fpp.fill_pptx_placeholders(src, {"s01_ph0": "覆盖测试"}, src)

            res = fpp.fill_pptx_placeholders(
                src,
                {
                    "replacements": {
                        "s01_ph0": "新标题\x0b清洗控制符",
                        "s01_ph1": "核心要点 A\n核心要点 B\n新增要点 C",
                        "s99_missing": "忽略项",
                    }
                },
                out,
            )
            self.assertTrue(res["ok"])
            self.assertEqual(res["replaced_count"], 2)
            self.assertEqual(res["unmatched_slots"], ["s99_missing"])

            prs_out = Presentation(str(out))
            out_s1 = prs_out.slides[0]
            out_title_run = out_s1.shapes.title.text_frame.paragraphs[0].runs[0]
            self.assertEqual(out_title_run.text, "新标题清洗控制符")
            self.assertEqual(out_title_run.font.size, Pt(36))
            self.assertTrue(out_title_run.font.bold)
            self.assertEqual(out_title_run.font.color.rgb, RGBColor(0x00, 0x2F, 0xA7))
            ea_out = out_title_run._r.find(qn("a:rPr")).find(qn("a:ea"))
            self.assertIsNotNone(ea_out)
            self.assertEqual(ea_out.get("typeface"), "Noto Sans SC")
            # 验证多行扩展保留 3 段且 <p:timing> 完好无损
            out_body_lines = [p.text for p in out_s1.placeholders[1].text_frame.paragraphs]
            self.assertEqual(out_body_lines, ["核心要点 A", "核心要点 B", "新增要点 C"])
            self.assertIsNotNone(out_s1._element.find(qn("p:timing")))

    def test_ingest_swiss_grid_build_first_draft_three_formats_pdf(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            td = Path(tmp)
            md_path = td / "swiss.md"
            md_path.write_text(
                "# 瑞士网格三格式交付验证\n"
                "单份 Markdown 同步产出可编辑 PPTX、离线网页与印刷级 PDF。\n\n"
                "## 项目背景与目标\n"
                "- 统一信息源：消除文档与演示稿两套维护成本。\n"
                "- 高对比秩序：以克莱因蓝锚点强化数据阅读层次。\n\n"
                "## 核心量化结果\n"
                "- 渲染达标率 99.2%，全量门禁缩短 64% 等待时长。\n"
                "- 三格式同步产出提速 4.2x，支持直接打印归档。\n\n"
                "## 结构模块对比\n"
                "| 环节 | 能力说明 |\n"
                "| --- | --- |\n"
                "| 文档摄取 | 纯标准库解析 Markdown 与 DOCX |\n"
                "| 瑞士网格 | 双高对比配方自动交替防撞脸 |\n"
                "| 三格式导出 | 原子提交 PPTX + HTML + PDF |\n",
                encoding="utf-8",
            )
            deck = td / "swiss-deck"
            proc_ing = subprocess.run(
                [
                    sys.executable, str(SCRIPTS / "build.py"), "ingest", str(deck),
                    "--doc", str(md_path), "--atmosphere", "swiss-grid", "--max-slides", "6",
                ],
                capture_output=True, text=True, encoding="utf-8", timeout=30,
            )
            self.assertEqual(proc_ing.returncode, 0, proc_ing.stderr + proc_ing.stdout)
            ing_summary = json.loads(proc_ing.stdout.strip().splitlines()[-1])
            self.assertTrue(ing_summary["ok"])
            self.assertGreaterEqual(ing_summary["slides"], 4)

            proc_build = subprocess.run(
                [sys.executable, str(SCRIPTS / "build.py"), "first-draft", str(deck), "--pdf"],
                capture_output=True, text=True, encoding="utf-8", timeout=90,
            )
            self.assertEqual(proc_build.returncode, 0, proc_build.stderr + proc_build.stdout)
            self.assertIn("pdf:", proc_build.stdout)

            pptx_p = deck / "dist" / "deck.pptx"
            html_p = deck / "dist" / "deck.html"
            pdf_p = deck / "dist" / "deck.pdf"
            self.assertTrue(pptx_p.is_file())
            self.assertTrue(html_p.is_file())
            self.assertTrue(pdf_p.is_file())

            pdf_bytes = pdf_p.read_bytes()
            self.assertTrue(pdf_bytes.startswith(b"%PDF-"))
            # 校验 PDF 页数严格等于幻灯片页数（零尾空白页）
            page_count = len(re.findall(rb"/Type\s*/Page\b", pdf_bytes))
            self.assertEqual(page_count, ing_summary["slides"], f"PDF 页数不符: {page_count} != {ing_summary['slides']}")


if __name__ == "__main__":
    unittest.main()
