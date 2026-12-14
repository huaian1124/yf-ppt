"""v2.20.0 真实 Playwright 端到端测试：DOM Slot 自动坐标、原生图解双端同步、CSS 线性渐变直出与 SVG 双轨嵌入。"""
from __future__ import annotations

import json
from pathlib import Path
import sys
import tempfile
import unittest
from zipfile import ZipFile

from pptx import Presentation
from pptx.oxml.ns import qn

REPO = Path(__file__).resolve().parents[1]
for _p in (REPO, REPO / "scripts", REPO / "engine" / "scripts"):
    if str(_p) not in sys.path:
        sys.path.insert(0, str(_p))

from tests._inproc import call_main
from scripts import build


class V2200BrowserE2ETests(unittest.TestCase):
    def test_first_draft_slots_diagrams_native_gradient_and_svg_blip(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            deck = Path(tmp) / "v220_e2e"
            slides_dir = deck / "web" / "slides"
            slides_dir.mkdir(parents=True)
            (deck / "web" / "theme.json").write_text(
                json.dumps({"palette": "swiss-stone", "motion": "refined"}, ensure_ascii=False),
                encoding="utf-8",
            )
            (slides_dir / "s01.html").write_text(
                '<!-- slide: {"slide_number":1,"bg":"#F2F0EB","transition":"morph"} -->\n'
                '<div style="padding:72px 96px;height:100%;display:flex;flex-direction:column;gap:28px;">\n'
                '  <h1 data-morph-id="headline" style="font-size:64px;color:var(--ink);margin:0;">系统吞吐与交付链路实测</h1>\n'
                '  <div class="layout-asym" style="flex:1;min-height:0;">\n'
                '    <div style="display:flex;flex-direction:column;gap:24px;">\n'
                '      <div style="padding:28px;border-radius:16px;background:linear-gradient(135deg, #F8F6F1 0%, #E6E0D6 100%);">\n'
                '        <p data-yf-value="perf:0:2" style="font-size:30px;color:var(--ink);margin:0;">核心集群三阶段优化后峰值吞吐达 {value} QPS。</p>\n'
                '      </div>\n'
                '      <svg width="160" height="64" viewBox="0 0 160 64" style="color:#C93B2B;">\n'
                '        <rect x="4" y="8" width="152" height="48" rx="10" fill="none" stroke="currentColor" stroke-width="4"/>\n'
                '        <circle cx="36" cy="32" r="10" fill="currentColor"/>\n'
                '      </svg>\n'
                '    </div>\n'
                '    <div data-yf-native-chart="perf" style="height:100%;"></div>\n'
                '  </div>\n'
                '</div>\n',
                encoding="utf-8",
            )
            (slides_dir / "s02.html").write_text(
                '<!-- slide: {"slide_number":2,"bg":"#F2F0EB","transition":"morph"} -->\n'
                '<div style="padding:72px 96px;height:100%;display:flex;flex-direction:column;gap:28px;">\n'
                '  <h1 data-morph-id="headline" style="font-size:52px;color:var(--ink);margin:0;">三步自动化交付架构</h1>\n'
                '  <div data-yf-slot="turn-area" data-yf-native-diagram="arch" style="flex:1;min-height:0;"></div>\n'
                '</div>\n',
                encoding="utf-8",
            )
            meta = {
                "title": "系统吞吐与交付架构汇报",
                "ratio": "16:9",
                "canvas": [1920, 1080],
                "slides": [
                    {
                        "title": "系统吞吐与交付链路实测",
                        "notes": "本页展示集群三季度吞吐变化，第三季度实测达到 4200 QPS。",
                        "charts": [
                            {
                                "id": "perf",
                                "type": "column",
                                "title": "季度峰值吞吐（QPS）",
                                "unit": "QPS",
                                "categories": ["Q1", "Q2", "Q3"],
                                "series": [{"name": "实测吞吐", "values": [1800, 2900, 4200]}],
                            }
                        ],
                    },
                    {
                        "title": "三步自动化交付架构",
                        "notes": "下一步按三步自动化交付架构推进，周五前由架构组冻结接口并评审上线。",
                        "diagrams": [
                            {
                                "id": "arch",
                                "kind": "flow",
                                "title": "端到端构建流水线",
                                "highlight": 1,
                                "items": [
                                    {"tag": "01", "title": "输入核验", "body": "统一口径与基线数据"},
                                    {"tag": "02", "title": "原生合成", "body": "槽位对齐与矢量直出"},
                                    {"tag": "03", "title": "自动质检", "body": "检查重叠与对比度"},
                                ],
                            }
                        ],
                        "motion_layers": [
                            {"type": "page_turn", "style": "panels", "slot": "turn-area", "z": "behind"}
                        ],
                    },
                ],
            }
            (deck / "yf-deck.json").write_text(json.dumps(meta, ensure_ascii=False, indent=2), encoding="utf-8")

            proc = call_main(build.main, ["first-draft", str(deck)])
            self.assertEqual(proc.returncode, 0, f"build first-draft 失败:\nSTDOUT:\n{proc.stdout}\nSTDERR:\n{proc.stderr}")

            # 1. 离线网页含图解 SVG 预览与自适应图表读数表
            deck_html = (deck / "dist" / "deck.html").read_text(encoding="utf-8")
            self.assertIn("端到端构建流水线", deck_html)
            self.assertIn("4200", deck_html)

            # 2. PPTX 核验：原生图表 + 原生线性渐变 <a:gradFill> + 双轨 SVG <asvg:svgBlip> + 原生图解形状 + page_turn 槽位落地
            pptx_path = deck / "dist" / "deck.pptx"
            self.assertTrue(pptx_path.is_file())
            prs = Presentation(pptx_path)
            self.assertEqual(len(prs.slides), 2)
            self.assertTrue(any(sh.has_chart for sh in prs.slides[0].shapes), "第 1 页省略 box 的原生图表未落位")
            self.assertTrue(
                any(sh._element.find(f"{qn('p:spPr')}/{qn('a:gradFill')}") is not None for sh in prs.slides[0].shapes),
                "第 1 页 CSS 线性渐变未直出原生 <a:gradFill>",
            )
            s2_names = [sh.name for sh in prs.slides[1].shapes]
            self.assertTrue(any(n.startswith("diag-arch-") for n in s2_names), f"第 2 页原生图解未写入：{s2_names}")
            self.assertTrue(any(n.startswith("!!turn-2-panels-") for n in s2_names), f"第 2 页 slot 翻页层未写入：{s2_names}")

            with ZipFile(pptx_path) as zf:
                svg_parts = [n for n in zf.namelist() if n.startswith("ppt/media/image_svg_") and n.endswith(".svg")]
                self.assertGreaterEqual(len(svg_parts), 1, "内联 SVG 未双轨嵌入原生 .svg 部件")
                self.assertIn("svgBlip", zf.read("ppt/slides/slide1.xml").decode("utf-8"))

            report = json.loads((deck / "dist" / "deck.first-draft.json").read_text(encoding="utf-8"))
            self.assertTrue(report["ok"])
            self.assertEqual(report["quality"]["layout_overlaps"], [])


if __name__ == "__main__":
    unittest.main()
