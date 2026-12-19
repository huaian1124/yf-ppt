"""yf-PPT v3.2.0 专项回归测试：8 套中式高审美配方与脚手架、压图真像素对比度实测、以及门禁分级与提速保护。"""
from __future__ import annotations

import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest

from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Pt

REPO = Path(__file__).resolve().parents[1]
SCRIPTS = REPO / "scripts"
ENGINE = REPO / "engine" / "scripts"
for _p in (REPO, SCRIPTS, ENGINE):
    if str(_p) not in sys.path:
        sys.path.insert(0, str(_p))

import aesthetic_audit
import build
import pixel_contrast
import scene_recipes
from tests._inproc import call_main
from tests import run_all


class V320RecipesAndFastGateTests(unittest.TestCase):
    def test_scene_recipes_pure_stdlib_python_S_and_eight_recipes(self) -> None:
        self.assertGreaterEqual(len(scene_recipes.RECIPE_CATALOG), 8)
        expected = {
            "cover-dusk-push",
            "editorial-push",
            "xuan-rail-editorial",
            "mist-gallery-focus",
            "obsidian-arc-kpi",
            "asym-compare",
            "data-focus",
            "finale-fade",
        }
        self.assertTrue(expected.issubset(set(scene_recipes.RECIPE_CATALOG.keys())))

        code = (
            f"import sys; sys.path.insert(0, {str(SCRIPTS)!r}); "
            "import scene_recipes as sr; "
            "print(len(sr.list_recipes()), len(sr.ATMOSPHERE_TOKENS))"
        )
        proc = subprocess.run([sys.executable, "-S", "-c", code], capture_output=True, text=True, timeout=15)
        self.assertEqual(proc.returncode, 0, proc.stderr)
        n_recipes, n_atm = (int(x) for x in proc.stdout.strip().split())
        self.assertGreaterEqual(n_recipes, 8)
        self.assertGreaterEqual(n_atm, 4)

    def test_scaffold_deck_and_build_cli_with_xss_escape_and_no_image_fallback(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            td = Path(tmp)
            deck = td / "demo-deck"
            plan_path = td / "plan.json"
            plan = {
                "title": "具身智能 <2026> 演进",
                "eyebrow": "TECH REVIEW · 2026",
                "footer": "工程演进复盘",
                "palette": "cinema-dusk",
                "rail_tabs": ["01 架构演进", "02 实测数据", "03 行动计划"],
                "slides": [
                    {"recipe": "cover-dusk-push", "title": "具身智能<script>alert(1)</script>", "subtitle": "无外图自动纯CSS渐晕降级"},
                    {"recipe": "editorial-push", "title": "空间推镜", "items": [{"heading": "要点一", "body": "全幅推进与单向遮罩。"}]},
                    {"recipe": "xuan-rail-editorial", "title": "宣纸三栏", "seal": "实测"},
                    {"recipe": "mist-gallery-focus", "title": "银雾展台"},
                    {"recipe": "obsidian-arc-kpi", "title": "黑银弧盘"},
                    {
                        "recipe": "asym-compare",
                        "title": "三层控制架构",
                        "diagram": {
                            "id": "ctrl-arch",
                            "kind": "layers",
                            "title": "具身控制栈",
                            "items": [{"tag": "L1", "title": "规划层", "body": "任务编排"}],
                        },
                    },
                    {
                        "recipe": "data-focus",
                        "title": "精度跃迁实测",
                        "headline_value": "0.02mm",
                        "chart": {
                            "id": "acc-chart",
                            "type": "column",
                            "title": "重复定位精度",
                            "categories": ["2024", "2025", "2026"],
                            "series": [{"name": "误差", "values": [80, 40, 20]}],
                        },
                        "math_block": {"id": "eq-torque", "latex": r"\tau = J^T F"},
                    },
                    {"recipe": "finale-fade", "title": "下阶段行动共识"},
                ],
            }
            plan_path.write_text(json.dumps(plan, ensure_ascii=False, indent=2), encoding="utf-8")

            res = call_main(build.main, ["scaffold", str(deck), "--plan", str(plan_path)])
            self.assertEqual(res.returncode, 0, res.stderr + res.stdout)
            summary = json.loads(res.stdout)
            self.assertTrue(summary["ok"])
            self.assertEqual(summary["slides"], 8)
            self.assertEqual(len(summary["recipes"]), 8)

            # 覆盖保护：未传 --overwrite 必须拒绝覆写
            with self.assertRaises(FileExistsError):
                scene_recipes.scaffold_deck(deck, plan, overwrite=False)

            # 检查 XSS 转义、无破图 <img>、统一右下角页码与透传对象
            s1_html = (deck / "web" / "slides" / "s01.html").read_text(encoding="utf-8")
            self.assertNotIn("<script>alert(1)</script>", s1_html)
            self.assertIn("&lt;script&gt;alert(1)&lt;/script&gt;", s1_html)
            self.assertNotIn("<img ", s1_html)  # 无外图时优雅降级为纯 CSS div
            self.assertIn("01 / 08", s1_html)
            self.assertIn('data-morph-id="scene-bg"', s1_html)

            manifest = json.loads((deck / "yf-deck.json").read_text(encoding="utf-8"))
            self.assertEqual(manifest["ratio"], "16:9")
            self.assertEqual(manifest["canvas"], [1920, 1080])
            self.assertEqual(len(manifest["slides"]), 8)
            self.assertEqual(manifest["slides"][5]["diagrams"][0]["id"], "ctrl-arch")
            self.assertEqual(manifest["slides"][6]["charts"][0]["id"], "acc-chart")
            self.assertEqual(manifest["slides"][6]["math_blocks"][0]["id"], "eq-torque")

    def test_pixel_contrast_pass_fail_unmeasured_and_aesthetic_audit_integration(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            td = Path(tmp)
            renders = td / "renders"
            renders.mkdir()

            # 构造 1 张 960x540 真实像素测试图：
            # 上半暗底 #12151C（配高对比浅白字 #F2F3F5 -> pixel_pass）
            # 下半浅灰底 #8A8E96（配低对比灰字 #767A82 -> pixel_fail）
            im = Image.new("RGB", (960, 540), (18, 21, 28))
            draw = ImageDraw.Draw(im)
            draw.rectangle((0, 270, 960, 540), fill=(138, 142, 150))
            # 模拟文字笔画像素（用于无 pptx 时的纯图像双峰估计也能验证）
            draw.rectangle((100, 90, 320, 130), fill=(242, 243, 245))
            draw.rectangle((100, 350, 320, 390), fill=(118, 122, 130))
            im.save(renders / "pptx-s1.png")

            # 构造配套 PPTX 提供精确 XML 字色
            prs = Presentation()
            prs.slide_width = 12192000
            prs.slide_height = 6858000
            s1 = prs.slides.add_slide(prs.slide_layouts[6])
            tb1 = s1.shapes.add_textbox(1000000, 1000000, 4000000, 800000)
            tb1.name = "GoodTitle"
            r1 = tb1.text_frame.paragraphs[0].add_run()
            r1.text = "清晰白字"
            r1.font.size = Pt(16)
            r1.font.color.rgb = RGBColor(242, 243, 245)

            tb2 = s1.shapes.add_textbox(1000000, 4000000, 4000000, 800000)
            tb2.name = "BadBody"
            r2 = tb2.text_frame.paragraphs[0].add_run()
            r2.text = "低对比灰字"
            r2.font.size = Pt(14)
            r2.font.color.rgb = RGBColor(118, 122, 130)

            pptx_path = td / "sample.pptx"
            prs.save(pptx_path)

            report_path = td / "deck.first-draft.json"
            risks = [
                {"page": 1, "shape": "GoodTitle", "text": "清晰白字", "bbox_pct": [8.0, 12.0, 30.0, 15.0], "status": "manual_review"},
                {"page": 1, "shape": "BadBody", "text": "低对比灰字", "bbox_pct": [8.0, 62.0, 30.0, 15.0], "status": "manual_review"},
                {"page": 9, "shape": "MissingSlide", "text": "缺失页图", "bbox_pct": [8.0, 10.0, 20.0, 10.0], "status": "manual_review"},
            ]
            report_path.write_text(json.dumps({"quality": {"background_risks": risks}}, ensure_ascii=False), encoding="utf-8")

            pc = pixel_contrast.audit_background_risks_pixels(renders, risks, pptx_path=pptx_path)
            self.assertEqual(pc["checked"], 2)
            self.assertEqual(pc["passed"], 1)
            self.assertEqual(pc["failed"], 1)
            self.assertEqual(pc["unmeasured"], 1)
            self.assertEqual(pc["items"][0]["status"], "pixel_pass")
            self.assertGreaterEqual(pc["items"][0]["min_contrast"], 12.0)
            self.assertEqual(pc["items"][1]["status"], "pixel_fail")
            self.assertLess(pc["items"][1]["min_contrast"], 2.0)
            # 缺失第 9 页渲染图时绝不编造分数
            self.assertEqual(pc["items"][2]["status"], "manual_review")

            # 联动 aesthetic_audit.py --report
            aa = aesthetic_audit.audit_render_dir(renders, write_overviews=False, report_path=report_path, pptx_path=pptx_path)
            self.assertIn("pixel_contrast", aa)
            self.assertEqual(aa["pixel_contrast"]["passed"], 1)
            self.assertEqual(aa["pixel_contrast"]["failed"], 1)
            self.assertTrue(any("压图/渐晕局部真像素对比度不足" in w for w in aa["warnings"]))

    def test_run_all_fast_changed_routing_and_release_gate_exclusivity(self) -> None:
        all_stems = {
            "test_build",
            "test_v2150_bg_browser",
            "test_v310_chinese_aesthetics",
            "test_v320_recipes_and_fast_gate",
            "test_first_draft",
        }
        picked = run_all._select_changed_test_stems(["scripts/scene_recipes.py", "scripts/pixel_contrast.py"], all_stems)
        self.assertIn("test_v320_recipes_and_fast_gate", picked)
        self.assertNotIn("test_v2150_bg_browser", picked)

        # --release-gate 严禁与 --fast 或 --changed 同用
        res = call_main(run_all.main, ["--release-gate", "--fast"])
        self.assertNotEqual(res.returncode, 0)
        res2 = call_main(run_all.main, ["--release-gate", "--changed"])
        self.assertNotEqual(res2.returncode, 0)

    def test_omml_math_block_emits_direct_a14m_for_powerpoint_desktop_rendering(self) -> None:
        import native_math_code
        from lxml import etree

        prs = Presentation()
        prs.slide_width = 12192000
        prs.slide_height = 6858000
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        tb = native_math_code.add_native_math_block(
            slide, {"id": "eq-com", "latex": r"\tau = M(q)\ddot{q} + J^T F", "box": [100, 780, 600, 120]}, 6350.0, 6350.0
        )
        xml = etree.tostring(tb._element, encoding="unicode")
        # PowerPoint 桌面实测：必须直挂 <a14:m> 到 <a:p> 下，不可外包 <mc:AlternateContent>（否则渲染为 0 像素空白）
        self.assertIn("oMathPara", xml)
        self.assertIn("endParaRPr", xml)
        self.assertNotIn("AlternateContent", xml)


if __name__ == "__main__":
    unittest.main()
