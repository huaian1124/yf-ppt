"""yf-PPT v4.4.0 回归测试：桌面 F5 放映帧率/黑闪探针与 verify_deck.py 三模块解耦兼容。"""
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
for _p in (str(SCRIPTS), str(ENGINE)):
    if _p not in sys.path:
        sys.path.insert(0, _p)

import playback_probe as pp


def _make_raw_mp4(ffmpeg_bin: str, out_mp4: Path, frames: list[bytes], *, width: int = 64, height: int = 36, fps: int = 30) -> None:
    cmd = [
        ffmpeg_bin, "-y", "-v", "error",
        "-f", "rawvideo", "-pix_fmt", "gray", "-s", f"{width}x{height}", "-r", str(fps),
        "-i", "pipe:0",
        "-pix_fmt", "yuv420p", "-c:v", "libx264", "-preset", "ultrafast", "-crf", "10",
        str(out_mp4),
    ]
    proc = subprocess.run(cmd, input=b"".join(frames), capture_output=True, timeout=20)
    if proc.returncode != 0:
        raise RuntimeError(proc.stderr.decode("utf-8", errors="replace"))


class V440PlaybackProbeAndVerifySplitTests(unittest.TestCase):
    def test_playback_probe_python_S_and_honest_unmeasured_fallback(self) -> None:
        code = (
            f"import sys; sys.path.insert(0, {str(SCRIPTS)!r}); "
            "import playback_probe as pp; "
            "print(callable(pp.analyze_recording_video), callable(pp.probe_powerpoint_playback), callable(pp.merge_telemetry_into_report))"
        )
        proc = subprocess.run([sys.executable, "-S", "-c", code], capture_output=True, text=True, timeout=15)
        self.assertEqual(proc.returncode, 0, proc.stderr)
        self.assertEqual(proc.stdout.strip(), "True True True")

        # 缺失文件必须诚实返回 status='unmeasured'、measured_fps=None，严禁编造帧率
        miss = pp.analyze_recording_video(Path("__nonexistent_yf_probe_video__.mp4"))
        self.assertFalse(miss["ok"])
        self.assertEqual(miss["status"], "unmeasured")
        self.assertIsNone(miss["measured_fps"])

        miss_pptx = pp.probe_powerpoint_playback(Path("__nonexistent_yf_probe__.pptx"))
        self.assertFalse(miss_pptx["ok"])
        self.assertEqual(miss_pptx["status"], "unmeasured")
        self.assertIsNone(miss_pptx["measured_fps"])

    def test_analyze_recording_video_smooth_vs_black_flash_and_report_merge(self) -> None:
        ffmpeg_bin, ffprobe_bin = pp.find_ffmpeg_bins()
        if not ffmpeg_bin or not ffprobe_bin:
            self.skipTest("ffmpeg/ffprobe unavailable")

        w, h = 64, 36
        px_n = w * h
        with tempfile.TemporaryDirectory() as tmp:
            td = Path(tmp)
            # 1. 构造 30fps 丝滑渐变过渡视频（10 帧静止亮底 -> 20 帧每帧步进渐变 -> 10 帧静止，零黑闪/零白闪）
            smooth_frames = [bytes([90]) * px_n] * 10
            for step in range(20):
                val = 90 + step * 5  # 90..185，每帧 MAD=5.0 > 0.8，零重复掉帧
                smooth_frames.append(bytes([val]) * px_n)
            smooth_frames.extend([bytes([185]) * px_n] * 10)
            smooth_mp4 = td / "smooth.mp4"
            _make_raw_mp4(ffmpeg_bin, smooth_mp4, smooth_frames, width=w, height=h, fps=30)

            res_ok = pp.analyze_recording_video(smooth_mp4, expected_transitions=1, sample_width=w, sample_height=h)
            self.assertTrue(res_ok["ok"], res_ok)
            self.assertEqual(res_ok["status"], "measured")
            self.assertGreaterEqual(res_ok["measured_fps"], 24.0)
            self.assertEqual(res_ok["black_flash_frames"], 0)
            self.assertEqual(res_ok["white_flash_frames"], 0)
            self.assertEqual(res_ok["detected_transitions"], 1)
            self.assertEqual(res_ok["verdict"], "smooth")

            # 2. 构造含 2 帧切黑闪屏的视频（10 帧灰底 -> 2 帧纯黑 0 -> 10 帧亮灰）
            flash_frames = [bytes([120]) * px_n] * 10 + [bytes([0]) * px_n] * 2 + [bytes([160]) * px_n] * 10
            flash_mp4 = td / "black-flash.mp4"
            _make_raw_mp4(ffmpeg_bin, flash_mp4, flash_frames, width=w, height=h, fps=30)

            res_bad = pp.analyze_recording_video(flash_mp4, sample_width=w, sample_height=h)
            self.assertTrue(res_bad["ok"], res_bad)
            self.assertGreaterEqual(res_bad["black_flash_frames"], 2)
            self.assertEqual(res_bad["verdict"], "janky")

            # 3. 报告合并与纯净 LF 校验
            report_p = td / "deck.first-draft.json"
            report_p.write_text(json.dumps({"ok": True, "slides": 5}, ensure_ascii=False), encoding="utf-8")
            merged = pp.merge_telemetry_into_report(report_p, res_ok)
            self.assertEqual(merged["slides"], 5)
            self.assertEqual(merged["playback_telemetry"]["status"], "measured")
            self.assertNotIn(b"\r\n", report_p.read_bytes())

    def test_verify_deck_modular_split_preserves_all_exports(self) -> None:
        import _verify_contrast
        import _verify_fidelity
        import _verify_pptx_audit
        import verify_deck

        verify_lines = len((ENGINE / "verify_deck.py").read_text(encoding="utf-8").splitlines())
        self.assertLess(verify_lines, 2400, f"verify_deck.py 应保持瘦身拆解后 <2400 行，当前 {verify_lines}")

        for sym in (
            "analyze_region_background_risks",
            "evaluate_rendered_text_contrast",
            "evaluate_text_card_containment",
            "render_pptx_to_pngs",
            "audit_pptx",
            "check_html_pptx_image_parity",
            "find_soffice",
            "mean_pixel_diff_pct",
            "stitch_side_by_side",
            "find_reference_images",
            "delta_e_cie76",
            "evaluate_slide_fidelity",
            "evaluate_deck_fidelity",
            "capture_html_slides",
            "describe_issues",
            "write_issue_crops",
        ):
            self.assertTrue(hasattr(verify_deck, sym), f"verify_deck 缺少重导出符号: {sym}")

        # 验证核心子模块直接调用与主模块重导出为同一函数对象
        self.assertIs(verify_deck.evaluate_rendered_text_contrast, _verify_contrast.evaluate_rendered_text_contrast)
        self.assertIs(verify_deck.audit_pptx, _verify_pptx_audit.audit_pptx)
        self.assertIs(verify_deck.evaluate_deck_fidelity, _verify_fidelity.evaluate_deck_fidelity)


if __name__ == "__main__":
    unittest.main()
