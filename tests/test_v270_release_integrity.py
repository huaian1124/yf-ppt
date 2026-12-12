"""v2.7.0 专项回归测试：标题摘要失效、首稿严格阻断、清晰度/帧率静态实测分层、自定义导出名预览追踪与发布前测试门禁。"""
from __future__ import annotations

import hashlib
from io import BytesIO
import json
from pathlib import Path
import re
import sys
import tempfile
import unittest
from unittest.mock import patch

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Pt

REPO = Path(__file__).resolve().parents[1]
for _p in (REPO / "scripts", REPO / "engine" / "scripts"):
    if str(_p) not in sys.path:
        sys.path.insert(0, str(_p))

from html_to_pptx import _apply_slide_transition
from motion_kit.ooxml import px
from scripts import build
import verify_first_draft
from tests._inproc import call_main
from tests import run_all


def _preview_data(deck: Path) -> dict:
    html = (deck / "review.html").read_text(encoding="utf-8")
    m = re.search(r'<script type="application/json" id="project">(.*?)</script>', html, re.S)
    assert m is not None
    return json.loads(m[1])


def _write_four_slide_stub_pptx(target: Path, finale_text: str) -> None:
    prs = Presentation()
    prs.slide_width = px(1920)
    prs.slide_height = px(1080)
    blank = prs.slide_layouts[6]
    coords = [(1300, 220, 420, 320), (1240, 280, 460, 340), (1180, 200, 500, 360), (1460, 120, 300, 180)]
    titles = ["年度产品演进复盘", "核心架构指标", "交付效率提升", finale_text]
    bodies = [
        "覆盖 14 个核心场景，稳定性达到 99.95%。",
        "峰值吞吐提升 2.3 倍，延迟降至 180 毫秒。",
        "自动化回归覆盖率提升至 92%，缺陷率下降 48%。",
        "",
    ]
    for idx in range(4):
        sl = prs.slides.add_slide(blank)
        fill = sl.background.fill
        fill.solid()
        fill.fore_color.rgb = RGBColor.from_string("F5F5F7")
        if idx > 0:
            _apply_slide_transition(sl, "morph", 760, native_morph=True)
        ax, ay, aw, ah = coords[idx]
        box = sl.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, px(ax), px(ay), px(aw), px(ah))
        box.name = "!!hero-card"
        box.fill.solid()
        box.fill.fore_color.rgb = RGBColor.from_string("0062CE")
        box.line.fill.background()

        tb = sl.shapes.add_textbox(px(120), px(200), px(960), px(140))
        r = tb.text_frame.paragraphs[0].add_run()
        r.text = titles[idx]
        r.font.name = "Noto Sans SC"
        r.font.size = Pt(34)
        r.font.bold = True
        r.font.color.rgb = RGBColor.from_string("1D1D1F")
        if bodies[idx]:
            tb2 = sl.shapes.add_textbox(px(120), px(360), px(960), px(160))
            r2 = tb2.text_frame.paragraphs[0].add_run()
            r2.text = bodies[idx]
            r2.font.name = "Noto Sans SC"
            r2.font.size = Pt(16)
            r2.font.color.rgb = RGBColor.from_string("1D1D1F")
    prs.save(target)


class V270ReleaseIntegrityTests(unittest.TestCase):
    def test_title_change_invalidates_digest_and_preview_download(self) -> None:
        """高优修复 1：保持 HTML 和图层不变，仅改整稿/页标题须使摘要失效并在预览中标记待导出。"""
        with tempfile.TemporaryDirectory() as tmp:
            deck = Path(tmp)
            (deck / "web").mkdir()
            (deck / "dist").mkdir()
            (deck / "web/index.html").write_text(
                "<!doctype html><html><head></head><body>稳定静态内容</body></html>", encoding="utf-8"
            )
            meta_path = deck / "yf-deck.json"
            meta = {
                "title": "硕士毕业论文答辩",
                "slides": [
                    {"title": "研究背景", "motion_layers": [{"type": "smart_finale", "mode": "auto"}]}
                ],
            }
            meta_path.write_text(json.dumps(meta, ensure_ascii=False), encoding="utf-8")
            self.assertEqual(call_main(build.main, ["export", str(deck), "--html-only"]).returncode, 0)

            bundled = (deck / "dist/deck.html").read_bytes()
            pptx_path = deck / "dist/deck.pptx"
            pptx_path.write_bytes(b"defense-finale-pptx")
            d1 = build.pptx_input_digest(bundled, meta)
            pptx_path.with_suffix(".yf.json").write_text(
                json.dumps({"input": d1, "output": hashlib.sha256(pptx_path.read_bytes()).hexdigest()}),
                encoding="utf-8",
            )
            self.assertEqual(call_main(build.main, ["preview", str(deck)]).returncode, 0)
            self.assertEqual(_preview_data(deck)["pptx"], "dist/deck.pptx")

            # 仅改整稿标题（答辩 → 预算立项评审），HTML 与 motion_layers 完全不变
            meta["title"] = "2026 年度预算立项评审"
            meta_path.write_text(json.dumps(meta, ensure_ascii=False), encoding="utf-8")
            d2 = build.pptx_input_digest(bundled, meta)
            self.assertNotEqual(d1, d2)
            self.assertEqual(call_main(build.main, ["preview", str(deck)]).returncode, 0)
            model = _preview_data(deck)
            self.assertEqual(model["pptx"], "")
            self.assertIn("PPTX 待重新导出", model["exportNotice"])

            # 重新导出并刷新回执后恢复下载，且再仅改页标题同样会触发失效
            pptx_path.write_bytes(b"decision-finale-pptx")
            pptx_path.with_suffix(".yf.json").write_text(
                json.dumps({"input": d2, "output": hashlib.sha256(pptx_path.read_bytes()).hexdigest()}),
                encoding="utf-8",
            )
            self.assertEqual(call_main(build.main, ["preview", str(deck)]).returncode, 0)
            self.assertEqual(_preview_data(deck)["pptx"], "dist/deck.pptx")

            meta["slides"][0]["title"] = "Q3 预算明细与排期"
            meta_path.write_text(json.dumps(meta, ensure_ascii=False), encoding="utf-8")
            self.assertNotEqual(d2, build.pptx_input_digest(bundled, meta))
            self.assertEqual(call_main(build.main, ["preview", str(deck)]).returncode, 0)
            self.assertEqual(_preview_data(deck)["pptx"], "")

    def test_first_draft_build_blocks_forbidden_thank_you_finale_by_default(self) -> None:
        """高优修复 2：默认 first-draft 构建与严格检查判据统一，直接拦截干瘪感谢页。"""
        with tempfile.TemporaryDirectory() as tmp:
            deck = Path(tmp)
            (deck / "web").mkdir()
            (deck / "web/index.html").write_text(
                "<!doctype html><html><head></head><body>四页示例</body></html>", encoding="utf-8"
            )
            meta = {
                "title": "年度产品演进复盘",
                "canvas": [1920, 1080],
                "slides": [{"title": f"P{i}"} for i in range(1, 5)],
            }
            (deck / "yf-deck.json").write_text(json.dumps(meta, ensure_ascii=False), encoding="utf-8")

            def _fake_compile(_src: Path, out: Path, **_kw) -> dict:
                _write_four_slide_stub_pptx(out, "感谢观看！")
                return {"ok": True}

            with patch("html_to_pptx.compile_html_to_pptx", side_effect=_fake_compile):
                # 默认严格阻断
                with self.assertRaises(ValueError) as ctx:
                    build.main(["first-draft", str(deck)])
                self.assertIn("通用致谢占位语", str(ctx.exception))
                self.assertFalse((deck / "dist/deck.pptx").exists())

                # 显式 --no-strict-aesthetic 可按需降级为预警放行
                build.main(["first-draft", str(deck), "--no-strict-aesthetic"])
                self.assertTrue((deck / "dist/deck.pptx").is_file())
                report = json.loads((deck / "dist/deck.first-draft.json").read_text(encoding="utf-8"))
                self.assertTrue(report["ok"])
                self.assertIn("generic-thank-you-finale", report["rule_tiers"]["blocking"])

    def test_resolution_static_precheck_and_unmeasured_fps_are_separated(self) -> None:
        """中优修复 3：1920px 仅满足 1080p 不再冒充 2K，且明确区分静态预检与未实测放映帧率。"""
        cases = [
            (None, "vector-only", True, None, True),
            (1280, "below-1080p", False, False, False),
            (1920, "1080p-only", True, False, False),
            (2560, "2k+", True, True, True),
        ]
        for width_px, exp_tier, exp_1080, exp_2k, exp_legacy_2k in cases:
            with self.subTest(width_px=width_px), tempfile.TemporaryDirectory() as tmp:
                prs = Presentation()
                prs.slide_width = px(1920)
                prs.slide_height = px(1080)
                sl = prs.slides.add_slide(prs.slide_layouts[6])
                if width_px is not None:
                    buf = BytesIO()
                    Image.new("RGB", (width_px, round(width_px * 9 / 16)), (245, 245, 247)).save(buf, format="JPEG")
                    buf.seek(0)
                    sl.shapes.add_picture(buf, 0, 0, prs.slide_width, prs.slide_height)
                tb = sl.shapes.add_textbox(px(120), px(200), px(960), px(120))
                r = tb.text_frame.paragraphs[0].add_run()
                r.text = "2027 核心实测指标提升 38%"
                r.font.size = Pt(28)
                r.font.color.rgb = RGBColor.from_string("1D1D1F")
                out = Path(tmp) / "res.pptx"
                prs.save(out)

                rep = verify_first_draft.audit(out, strict_aesthetic=True)
                q = rep["quality"]
                ar = q["asset_resolution"]
                self.assertEqual(ar["tier"], exp_tier)
                self.assertEqual(ar["meets_1080p"], exp_1080)
                self.assertEqual(ar["meets_2k"], exp_2k)
                self.assertEqual(q["hi_res_2k_ready"], exp_legacy_2k)
                self.assertTrue(q["static_precheck"]["static_smoothness_pass"])
                self.assertEqual(q["playback_telemetry"]["status"], "unmeasured")
                self.assertIsNone(q["playback_telemetry"]["measured_fps"])

    def test_custom_out_name_and_default_export_update_preview_target_and_hash(self) -> None:
        """中优修复 4：连续导出默认名与自定义名，预览台须追踪实际输出路径与 SHA-256。"""
        with tempfile.TemporaryDirectory() as tmp:
            deck = Path(tmp)
            (deck / "web").mkdir()
            (deck / "web/index.html").write_text(
                "<!doctype html><html><head></head><body>自定义文件名测试</body></html>", encoding="utf-8"
            )
            meta = {"title": "自定义导出校验", "canvas": [1920, 1080], "slides": [{"title": "封面"}]}
            (deck / "yf-deck.json").write_text(json.dumps(meta, ensure_ascii=False), encoding="utf-8")

            counter = {"n": 0}

            def _fake_compile(_src: Path, out: Path, **_kw) -> dict:
                counter["n"] += 1
                prs = Presentation()
                prs.slide_width = px(1920)
                prs.slide_height = px(1080)
                sl = prs.slides.add_slide(prs.slide_layouts[6])
                tb = sl.shapes.add_textbox(px(120), px(200), px(960), px(120))
                tb.text_frame.paragraphs[0].add_run().text = f"导出版本 #{counter['n']}"
                prs.save(out)
                return {"ok": True}

            with patch("html_to_pptx.compile_html_to_pptx", side_effect=_fake_compile):
                # 1. 导出默认名 deck.pptx
                build.main(["export", str(deck)])
                d_sha = hashlib.sha256((deck / "dist/deck.pptx").read_bytes()).hexdigest()
                m1 = _preview_data(deck)
                self.assertEqual(m1["pptx"], "dist/deck.pptx")
                self.assertEqual(m1["pptxSha256"], d_sha)

                # 2. 导出自定义名 custom-v2.pptx
                build.main(["export", str(deck), "--out-name", "custom-v2.pptx"])
                c_sha = hashlib.sha256((deck / "dist/custom-v2.pptx").read_bytes()).hexdigest()
                self.assertNotEqual(d_sha, c_sha)
                m2 = _preview_data(deck)
                self.assertEqual(m2["pptx"], "dist/custom-v2.pptx")
                self.assertEqual(m2["pptxSha256"], c_sha)

                # 3. 单独执行 preview 不传 --out-name，仍追踪最近导出的 custom-v2.pptx
                build.main(["preview", str(deck)])
                m3 = _preview_data(deck)
                self.assertEqual(m3["pptx"], "dist/custom-v2.pptx")
                self.assertEqual(m3["pptxSha256"], c_sha)

                # 4. 再次导出默认名，预览回切至 dist/deck.pptx 且哈希同步刷新
                build.main(["export", str(deck)])
                d2_sha = hashlib.sha256((deck / "dist/deck.pptx").read_bytes()).hexdigest()
                m4 = _preview_data(deck)
                self.assertEqual(m4["pptx"], "dist/deck.pptx")
                self.assertEqual(m4["pptxSha256"], d2_sha)

                # 5. preview 显式传 --out-name custom-v2.pptx 可定向回看该自定义稿
                build.main(["preview", str(deck), "--out-name", "custom-v2.pptx"])
                m5 = _preview_data(deck)
                self.assertEqual(m5["pptx"], "dist/custom-v2.pptx")
                self.assertEqual(m5["pptxSha256"], c_sha)

    def test_run_all_reports_missing_deps_omitted_jobs_and_blocks_release_gate(self) -> None:
        """中优修复 5：缺少依赖或未调度测试时单列报告，--release-gate 必须返回非零阻断。"""
        with tempfile.TemporaryDirectory() as tmp:
            fake_tests = Path(tmp)
            # 构造一个最小测试文件与一个被列在 PLAYWRIGHT_TEST_FILES 的测试文件
            (fake_tests / "test_verify_summary.py").write_text(
                "import unittest\nclass Dummy(unittest.TestCase):\n    def test_ok(self): pass\n",
                encoding="utf-8",
            )
            (fake_tests / "dsh_plugin.test.mjs").write_text("", encoding="utf-8")

            with (
                patch.object(run_all, "TESTS_DIR", fake_tests),
                patch.object(run_all, "_probe_modules", return_value={"cv2", "scipy", "pymupdf"}),
                patch.object(run_all, "_discover_runtime_python", return_value=None),
                patch.object(run_all, "_probe_binary", return_value=None),
                patch("shutil.which", return_value=None),
            ):
                proc_gate = call_main(run_all.main, ["--json", "--release-gate"])
                self.assertEqual(proc_gate.returncode, 1)
                data = json.loads(proc_gate.stdout)
                self.assertFalse(data["ok"])
                self.assertFalse(data["release_gate_passed"])
                for dep in ("playwright", "ffmpeg", "ffprobe", "node"):
                    self.assertIn(dep, data["missing_dependencies"])
                omitted_labels = {o["label"] for o in data["omitted_jobs"]}
                self.assertIn("test_verify_summary", omitted_labels)
                self.assertIn("dsh_plugin.test.mjs", omitted_labels)
                self.assertTrue(data["gate_violations"])


if __name__ == "__main__":
    unittest.main()
