"""yf-PPT v4.5.0 回归测试：确定性诊断自动微修闭环（auto_repair.py / build.py repair）与 html_to_pptx.py 二次瘦身重导出契约。"""
from __future__ import annotations

import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

REPO = Path(__file__).resolve().parents[1]
SCRIPTS = REPO / "scripts"
ENGINE = REPO / "engine" / "scripts"
TESTS_DIR = REPO / "tests"
for _p in (str(SCRIPTS), str(ENGINE), str(TESTS_DIR)):
    if _p not in sys.path:
        sys.path.insert(0, _p)


class V450AutoRepairAndH2PSplitTests(unittest.TestCase):
    def test_auto_repair_python_S_pure_stdlib(self) -> None:
        code = (
            f"import sys; sys.path.insert(0, {str(SCRIPTS)!r}); "
            "import auto_repair as ar; "
            "print(ar.SCHEMA_VERSION, ar.MIN_BODY_FONT_PX, ar.MIN_TITLE_FONT_PX, "
            "callable(ar.repair_deck), callable(ar.load_repair_inputs))"
        )
        proc = subprocess.run([sys.executable, "-S", "-c", code], capture_output=True, text=True, timeout=15)
        self.assertEqual(proc.returncode, 0, proc.stderr)
        self.assertEqual(proc.stdout.strip(), "yf-auto-repair/v1 28.0 48.0 True True")

    def test_repair_num_unit_split_and_idempotency(self) -> None:
        import auto_repair as ar

        src = (
            '<section class="slide">'
            '<style>.box{width:120px}</style>'
            '<p>实测帧率达 120<br/>fps，2026<br>年同比增幅 4.5<br />%</p>'
            '<code>120<br>fps</code>'
            '</section>'
        )
        fixed, count = ar.repair_num_unit_split_html(src)
        self.assertGreater(count, 0)
        self.assertNotIn("120<br/>fps", fixed)
        self.assertNotIn("2026<br>年", fixed)
        self.assertIn('class="yf-nowrap"', fixed)
        # style 与 code 内容严禁破坏
        self.assertIn("<style>.box{width:120px}</style>", fixed)
        self.assertIn("<code>120<br>fps</code>", fixed)

        # 二次运行必须 100% 幂等（0 改动）
        fixed2, count2 = ar.repair_num_unit_split_html(fixed)
        self.assertEqual(count2, 0)
        self.assertEqual(fixed2, fixed)

    def test_repair_cjk_widow_safe_and_conservative(self) -> None:
        import auto_repair as ar

        # 短标题（<=14 字）去掉多余 <br/> 消除孤字
        short_html = '<section><h1 class="slide-title">人工智能时代<br/>变革</h1></section>'
        out1, info1 = ar.repair_cjk_widow_html(short_html, sample="时代 / 变革")
        self.assertEqual(info1["status"], "applied")
        self.assertIn('<h1 class="slide-title">人工智能时代变革</h1>', out1)

        # 长标题（>14 字）将 <br/> 左移 2 字消除孤字
        long_html = '<section><h1>面向大规模科学计算的国产自主智算架构演进<br/>之路</h1></section>'
        out2, info2 = ar.repair_cjk_widow_html(long_html, sample="架构演进 / 之路")
        self.assertEqual(info2["status"], "applied")
        self.assertIn("架构<br/>演进之路</h1>", out2)

        # 含嵌套标签时保守跳过，绝不破坏样式
        nested_html = '<section><h1><span>人工智能</span>时代<br/>变革</h1></section>'
        out3, info3 = ar.repair_cjk_widow_html(nested_html, sample="时代 / 变革")
        self.assertEqual(info3["status"], "skipped_manual")
        self.assertEqual(out3, nested_html)

    def test_repair_pixel_contrast_strengthen_and_inject(self) -> None:
        import auto_repair as ar

        # 1. 已有遮罩：按原极性阶梯加深 +0.14，上限 0.88
        has_scrim = (
            '<section class="slide">'
            '<img src="bg.jpg" style="width:1920px;height:1080px"/>'
            '<div class="hero-scrim" style="background:linear-gradient(90deg, rgba(10,14,22,0.35), rgba(10,14,22,0.10))"></div>'
            '<h1 style="color:#fff">标题</h1></section>'
        )
        out1, info1 = ar.repair_pixel_contrast_html(has_scrim)
        self.assertEqual(info1["status"], "applied")
        self.assertIn("rgba(10, 14, 22, 0.49)", out1.replace("rgba(10,14,22,0.49)", "rgba(10, 14, 22, 0.49)"))

        # 达上限后不再盲改
        at_cap = (
            '<section><div class="hero-scrim" '
            'style="background:rgba(10,14,22,0.88)"></div><h1>标题</h1></section>'
        )
        out_cap, info_cap = ar.repair_pixel_contrast_html(at_cap)
        self.assertEqual(info_cap["status"], "skipped_manual")
        self.assertEqual(out_cap, at_cap)

        # 2. 无遮罩但有全幅图：注入 data-yf-auto-scrim="1"，二次运行加固而非重复注入
        no_scrim = (
            '<section class="slide theme-dark">'
            '<img class="bg" src="bright.jpg"/>'
            '<h1 style="color:#ffffff">亮图压字测试</h1></section>'
        )
        out2, info2 = ar.repair_pixel_contrast_html(no_scrim)
        self.assertEqual(info2["status"], "applied")
        self.assertEqual(out2.count('data-yf-auto-scrim="1"'), 1)
        out3, info3 = ar.repair_pixel_contrast_html(out2)
        self.assertEqual(info3["status"], "applied")
        self.assertEqual(out3.count('data-yf-auto-scrim="1"'), 1)

    def test_repair_layout_overflow_clamps_28px_floor_and_idempotent(self) -> None:
        import auto_repair as ar

        html_src = (
            '<section class="slide">'
            '<h1 style="font-size:50px; line-height:1.45">大标题</h1>'
            '<p style="font-size:30px; line-height:1.50">正文必须守住十四磅底线</p>'
            '</section>'
        )
        fixed, changes = ar.repair_layout_overflow_html(html_src)
        self.assertGreaterEqual(len(changes), 2)
        # 50 * 0.92 = 46 -> 严格钳位 48px；30 * 0.92 = 27.6 -> 严格钳位 28px（14pt 红线）
        self.assertIn("font-size:48px", fixed.replace(": ", ":"))
        self.assertIn("font-size:28px", fixed.replace(": ", ":"))
        self.assertIn('data-yf-tuned="1"', fixed)
        # 二次运行幂等跳过已调元素
        fixed2, changes2 = ar.repair_layout_overflow_html(fixed)
        self.assertEqual(changes2, [])
        self.assertEqual(fixed2, fixed)

    def test_repair_deck_end_to_end_dry_run_build_cli_and_traversal_guard(self) -> None:
        import auto_repair as ar
        import build

        with tempfile.TemporaryDirectory() as tmp:
            deck = Path(tmp) / "demo-deck"
            (deck / "web" / "slides").mkdir(parents=True)
            (deck / "dist" / "visual-audit").mkdir(parents=True)

            (deck / "yf-deck.json").write_text(
                json.dumps(
                    {
                        "title": "自动微修测试",
                        "slides": [
                            {"id": "s01", "file": "web/slides/s01.html", "title": "首页"},
                            {"id": "s02", "file": "web/slides/s02.html", "title": "问题页"},
                            {"id": "s03", "file": "web/slides/s03.html", "title": "洁净页"},
                        ],
                    },
                    ensure_ascii=False,
                ),
                encoding="utf-8",
            )
            s1_orig = '<section class="slide"><h1 class="slide-title">新一代智算引擎<br/>发布</h1></section>\n'
            s2_orig = (
                '<section class="slide theme-dark">'
                '<img src="bg.jpg"/>'
                '<p>峰值算力 120<br/>fps，能效提升 35<br/>%</p></section>\n'
            )
            s3_orig = '<section class="slide"><h1>洁净对照页</h1><p>一切正常。</p></section>\n'
            (deck / "web" / "slides" / "s01.html").write_text(s1_orig, encoding="utf-8", newline="\n")
            (deck / "web" / "slides" / "s02.html").write_text(s2_orig, encoding="utf-8", newline="\n")
            (deck / "web" / "slides" / "s03.html").write_text(s3_orig, encoding="utf-8", newline="\n")

            (deck / "dist" / "deck.first-draft.json").write_text(
                json.dumps(
                    {
                        "ok": True,
                        "quality": {
                            "typography_notes": {
                                "issues": [
                                    {"page": 1, "code": "cjk-widow", "sample": "引擎 / 发布"},
                                    {"page": 2, "code": "num-unit-split", "sample": "120\\nfps"},
                                ]
                            },
                            "background_risks": [],
                            "layout_overlaps": [],
                        },
                        "pages": [],
                    },
                    ensure_ascii=False,
                ),
                encoding="utf-8",
            )
            (deck / "dist" / "visual-audit" / "visual-audit.json").write_text(
                json.dumps(
                    {
                        "aesthetic_audit": {
                            "pixel_contrast": {
                                "failed": 1,
                                "failed_items": [
                                    {"page": 2, "shape": "TextBox 1", "min_contrast": 2.1, "threshold": 4.5}
                                ],
                            }
                        }
                    },
                    ensure_ascii=False,
                ),
                encoding="utf-8",
            )

            # 1. dry-run 不修改磁盘
            dry = ar.repair_deck(deck, dry_run=True)
            self.assertTrue(dry["ok"])
            self.assertTrue(dry["dry_run"])
            self.assertEqual(dry["repaired_slides"], [1, 2])
            self.assertEqual(dry["only_slides_arg"], "1,2")
            self.assertEqual((deck / "web" / "slides" / "s01.html").read_text(encoding="utf-8"), s1_orig)

            # 2. build.py repair --dry-run CLI 透传正常
            from _inproc import call_main

            res_cli = call_main(build.main, ["repair", str(deck), "--dry-run"])
            self.assertEqual(res_cli.returncode, 0, res_cli.stderr)
            cli_json = json.loads(res_cli.stdout.strip().splitlines()[-1])
            self.assertEqual(cli_json["repaired_slides"], [1, 2])
            self.assertFalse(cli_json["rebuilt"])

            # 3. 正式落盘修改，仅改 s01/s02，s03 字节不变，且 LF 洁净
            applied = ar.repair_deck(deck, dry_run=False)
            self.assertEqual(applied["repaired_slides"], [1, 2])
            self.assertGreaterEqual(applied["applied_count"], 3)
            self.assertNotIn("\r\n", (deck / "web" / "slides" / "s02.html").read_bytes().decode("utf-8"))
            self.assertEqual((deck / "web" / "slides" / "s03.html").read_text(encoding="utf-8"), s3_orig)

            # 4. 清除 pixel_fail 后再次运行应 0 改动（验证排版幂等）
            (deck / "dist" / "visual-audit" / "visual-audit.json").write_text(
                json.dumps({"aesthetic_audit": {"pixel_contrast": {"failed": 0, "failed_items": []}}}),
                encoding="utf-8",
            )
            again = ar.repair_deck(deck, dry_run=False)
            self.assertEqual(again["repaired_slides"], [])
            self.assertEqual(again["applied_count"], 0)

            # 5. 路径穿越拦截
            (deck / "yf-deck.json").write_text(
                json.dumps({"slides": [{"id": "s01", "file": "../../escape.html"}]}),
                encoding="utf-8",
            )
            with self.assertRaises(ValueError):
                ar.repair_deck(deck, dry_run=True)

    def test_html_to_pptx_v450_split_reexports_and_line_budget(self) -> None:
        import _manifest_audit as ma
        import _slide_motion_emit as sme
        import html_to_pptx as h2p

        h2p_lines = len((ENGINE / "html_to_pptx.py").read_text(encoding="utf-8").splitlines())
        self.assertLess(h2p_lines, 2700, f"html_to_pptx.py 瘦身后行数超出预期：{h2p_lines}")
        self.assertTrue((ENGINE / "_slide_motion_emit.py").is_file())
        self.assertTrue((ENGINE / "_manifest_audit.py").is_file())

        for sym in (
            "_NS_P", "_NS_P14", "_NS_P159", "_NS_MC", "_MOTION_DEFAULTS",
            "_insert_slide_motion_node", "_apply_slide_transition",
            "_build_entrance_effect_xml", "_apply_slide_timing",
        ):
            self.assertIs(getattr(h2p, sym), getattr(sme, sym), f"重导出符号不一致: {sym}")

        for sym in (
            "MANIFEST_VERSION", "_VALID_MANIFEST_ITEM_KINDS", "_is_within_root",
            "_resolve_local_img_path", "_image_has_transparency", "_extract_single_bg_url",
            "audit_pptx_timing_xml", "audit_compiled_pptx", "_is_finite_num",
            "extract_slide_capture_requests", "validate_slide_manifest",
            "_normalize_asset_key_variants", "_ManifestAssetResolver",
            "get_unfulfilled_capture_requests",
        ):
            self.assertIs(getattr(h2p, sym), getattr(ma, sym), f"重导出符号不一致: {sym}")

    def test_entry_token_budget_and_v450_version_sync(self) -> None:
        skill_bytes = (REPO / "SKILL.md").read_bytes()
        first_bytes = (REPO / "references" / "first-draft.md").read_bytes()
        self.assertNotIn(b"\r\n", skill_bytes)
        self.assertNotIn(b"\r\n", first_bytes)
        self.assertLessEqual(len(skill_bytes) + len(first_bytes), 5800)

        pkg = json.loads((REPO / "package.json").read_text(encoding="utf-8"))
        self.assertEqual(pkg["version"], "4.5.0")
        skill_txt = skill_bytes.decode("utf-8")
        self.assertIn('version: "4.5.0"', skill_txt)
        self.assertIn("19色板", skill_txt)


if __name__ == "__main__":
    unittest.main()
