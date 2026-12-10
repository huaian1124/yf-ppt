"""覆盖三种时序和逐帧写入 120 fps 码流的回归。"""
import json
import os
from pathlib import Path
import shutil
import sys
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

import cv2
import numpy as np

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts/cinematic"))
from motion import EFFECTS, FPS, FRAME_COUNT, HEIGHT, PRESET, WIDTH, render
from video import inspect_video, prepare, verify_frame_clock


class HighMotionTests(unittest.TestCase):
    def test_effects_draw_distinct_full_hd_frames_and_return_towards_start(self):
        thread_count = cv2.getNumThreads()
        cv2.setNumThreads(2)
        self.addCleanup(cv2.setNumThreads, thread_count)
        photo = np.full((HEIGHT, WIDTH, 3), (10, 40, 68), np.uint8)
        cv2.rectangle(photo, (725, 60), (1700, 780), (177, 119, 71), -1)
        next_photo = np.flip(photo, axis=1).copy()
        for name, effect in EFFECTS.items():
            with self.subTest(name=name):
                draw = effect(photo, next_photo) if name == "window" else effect(photo)
                first, middle, last = (draw(t) for t in (0, .5, 1))
                self.assertEqual(first.shape, (1080, 1920, 3))
                self.assertEqual(first.dtype, np.uint8)
                self.assertGreater(cv2.absdiff(first, middle).mean(), 3.0)
                self.assertLess(cv2.absdiff(first, last).mean(), 1.0)
                if name == "window":
                    np.testing.assert_array_equal(first[:60], middle[:60])

    def test_input_validation_preserves_user_images(self):
        with TemporaryDirectory() as scratch:
            photo = Path(scratch) / "user-photo.jpg"
            photo.write_bytes(b"keep")
            with self.assertRaisesRegex(ValueError, "2 张"):
                render("window", [photo], photo.with_suffix(".mp4"), photo.with_suffix(".png"), None, None)
            with self.assertRaisesRegex(ValueError, "输入文件分开"):
                render("rings", [photo], photo, photo.with_suffix(".png"), None, None)
            self.assertEqual(photo.read_bytes(), b"keep")

    def test_higher_bitrate_is_hq_and_compact_budget_still_applies(self):
        stream = {"codec_type": "video", "codec_name": "h264", "profile": "Main", "level": 51,
                  "width": 1920, "height": 1080, "pix_fmt": "yuv420p", "has_b_frames": 0,
                  "bit_rate": "4500000", "avg_frame_rate": "120/1", "r_frame_rate": "120/1"}
        reply = json.dumps({"streams": [stream], "format": {"format_name": "mp4"}})
        with TemporaryDirectory() as scratch, patch("video.command", return_value=reply):
            clip = Path(scratch) / "sample.mp4"
            clip.write_bytes(b"\0\0\0\x08moov")
            self.assertEqual(inspect_video(clip, "ffprobe")["preset"], PRESET)
            with self.assertRaisesRegex(ValueError, "bit_rate"):
                inspect_video(clip, "ffprobe", "1080p120")

    def test_streamed_frames_verify_exact_120_fps_clock(self):
        ffmpeg = os.environ.get("YF_PPT_FFMPEG") or shutil.which("ffmpeg")
        ffprobe = os.environ.get("YF_PPT_FFPROBE") or shutil.which("ffprobe")
        if not ffmpeg or not ffprobe:
            self.skipTest("高刷烟测需要 ffmpeg 和 ffprobe。")
        self.assertEqual(FRAME_COUNT, 480)
        with TemporaryDirectory() as scratch:
            output, poster = (Path(scratch) / name for name in ("video.mp4", "poster.png"))

            def frames():
                for index in range(8):
                    frame = np.zeros((HEIGHT, WIDTH, 3), np.uint8)
                    frame[100:200, 100+index*40:200+index*40] = (90, 140, 180)
                    yield frame

            result = prepare("-", output, poster, ffmpeg, ffprobe, raw=True, preset=PRESET, frames=frames())
            self.assertEqual((result["fps"], result["frames"], result["size"]), (FPS, 8, [1920, 1080]))
            self.assertTrue(poster.is_file())
            with self.assertRaisesRegex(ValueError, "7 帧"):
                verify_frame_clock(output, ffprobe, FPS, 7)


if __name__ == "__main__":
    unittest.main()
