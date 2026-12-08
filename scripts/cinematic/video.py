"""转码并核验 PPT 背景视频和静态首帧。"""
from __future__ import annotations

import argparse
from fractions import Fraction
import json
from pathlib import Path
import shutil
import subprocess
import sys
from tempfile import TemporaryDirectory

sys.path.append(str(Path(__file__).resolve().parents[1] / "morph"))
from common import emit, protect_output

DEFAULT_PRESET = "720p60"
PRESETS = {
    DEFAULT_PRESET: ((1280, 720), 60, 40, 2000),
    "1080p120": ((1920, 1080), 120, 51, 3000),
}
POSTER = (1920, 1080)
MAX_BYTES = 1500000
ENCODER = ("-c:v", "libx264", "-preset", "medium", "-tune", "fastdecode",
           "-profile:v", "main", "-pix_fmt", "yuv420p", "-crf", "23", "-bf", "0",
           "-weightp", "1", "-x264-params", "vbv-init=0.1",
           "-color_range", "tv", "-colorspace", "bt709", "-color_primaries", "bt709", "-color_trc", "bt709",
           "-movflags", "+faststart", "-an")


def binary(name, chosen=None, sibling=None):
    candidate = chosen or shutil.which(name)
    if not candidate and sibling:
        path = Path(sibling).with_name(name + Path(sibling).suffix)
        candidate = path if path.is_file() else None
    if not candidate:
        raise ValueError(f"找不到 {name}，请显式传入 --{name}。")
    return str(candidate)


def command(*args):
    result = subprocess.run([str(arg) for arg in args], stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                            encoding="utf-8", errors="replace", timeout=120)
    if result.returncode:
        raise ValueError(result.stderr.strip()[-900:] or f"命令失败：{args[0]}")
    return result.stdout


def faststart(data):
    offset = 0
    while offset + 8 <= len(data):
        count = int.from_bytes(data[offset:offset + 4], "big")
        kind = data[offset + 4:offset + 8]
        header = 8
        if count == 1:
            header = 16
            count = int.from_bytes(data[offset + 8:offset + 16], "big")
        if count == 0:
            count = len(data) - offset
        if count < header or offset + count > len(data):
            break
        if kind in (b"moov", b"mdat"):
            return kind == b"moov"
        offset += count
    return False


def inspect_video(path, ffprobe):
    length = path.stat().st_size
    if length >= MAX_BYTES:
        raise ValueError(f"背景视频 {length} 字节，须小于 1500 KB。")
    report = json.loads(command(ffprobe, "-v", "error", "-show_streams", "-show_format", "-of", "json", path))
    streams = report["streams"]
    if len(streams) != 1 or streams[0].get("codec_type") != "video":
        raise ValueError("背景视频须只有一条视频流。")
    stream = streams[0]
    size = (stream.get("width"), stream.get("height"))
    preset = next((name for name, settings in PRESETS.items() if settings[0] == size), None)
    if preset is None:
        raise ValueError(f"不支持 {size[0]}×{size[1]} 背景视频，可用档位为 {', '.join(PRESETS)}。")
    _, fps, level, max_kbps = PRESETS[preset]
    rate = int(stream.get("bit_rate") or report["format"].get("bit_rate") or 0)
    required = {"codec_name": "h264", "profile": "Main", "level": level, "pix_fmt": "yuv420p", "has_b_frames": 0}
    wrong = [field for field, value in required.items() if stream.get(field) != value]
    if Fraction(stream["avg_frame_rate"]) != fps or Fraction(stream["r_frame_rate"]) != fps:
        wrong.append("fps")
    if not 0 < rate <= max_kbps * 1000:
        wrong.append("bit_rate")
    if "mp4" not in report["format"]["format_name"].split(",") or not faststart(path.read_bytes()):
        wrong.append("mp4_faststart")
    if wrong:
        raise ValueError(f"视频不符合 {preset} 编码要求（{', '.join(wrong)}）。请用 video.py 重新转码。")
    return {"preset": preset, "bytes": length, "video_bit_rate": rate, "fps": fps, "size": list(size),
            "profile": "Main", "level": level, "b_frames": 0, "audio_streams": 0, "faststart": True}


def first_frame(clip, frame, ffmpeg):
    command(ffmpeg, "-nostdin", "-v", "error", "-i", clip, "-frames:v", "1", "-vf",
            "scale=1920:1080:flags=lanczos", frame)


def prepare(source, out, poster, ffmpeg, ffprobe, raw=False, preset=DEFAULT_PRESET):
    if source != "-" and not Path(source).is_file():
        raise ValueError("源视频须为本地文件。")
    if source == "-" and not raw:
        raise ValueError("通过标准输入传帧时须使用 --raw。")
    input_path = Path(source) if source != "-" else None
    protect_output(out, input_path, poster)
    protect_output(poster, input_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    poster.parent.mkdir(parents=True, exist_ok=True)
    (width, height), fps, level, max_kbps = PRESETS[preset]
    raw_flags = ["-f", "rawvideo", "-pix_fmt", "rgb24", "-s", f"{width}x{height}", "-r", str(fps)] if raw else []
    format_flags = ("-level:v", f"{level // 10}.{level % 10}", "-maxrate", f"{max_kbps}k",
                    "-bufsize", f"{2 * max_kbps}k", "-g", str(fps // 2))
    with TemporaryDirectory(dir=out.parent, prefix=".yf-video-") as scratch:
        scratch = Path(scratch)
        clip, frame = scratch / "video.mp4", scratch / "poster.png"
        filters = (f"fps={fps},scale={width}:{height}:force_original_aspect_ratio=increase:out_range=tv:"
                   f"out_color_matrix=bt709,crop={width}:{height},setsar=1")
        command(ffmpeg, "-nostdin", "-v", "error", *raw_flags, "-i", source, "-map", "0:v:0",
                "-vf", filters, *ENCODER, *format_flags, clip)
        receipt = inspect_video(clip, ffprobe)
        first_frame(clip, frame, ffmpeg)
        shutil.copyfile(frame, poster)
        clip.replace(out)
    return {"output": str(out), "poster": str(poster), **receipt}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--in", dest="source", required=True)
    parser.add_argument("--out", type=Path, required=True)
    parser.add_argument("--poster", type=Path, required=True)
    parser.add_argument("--ffmpeg")
    parser.add_argument("--ffprobe")
    parser.add_argument("--preset", choices=PRESETS, default=DEFAULT_PRESET,
                        help="视频档位，默认 720p60")
    parser.add_argument("--raw", action="store_true", help="输入为所选档位对应尺寸及帧率的 RGB24 原始帧")
    args = parser.parse_args()
    try:
        encoder = binary("ffmpeg", args.ffmpeg)
        probe = binary("ffprobe", args.ffprobe, encoder)
        emit(prepare(args.source, args.out, args.poster, encoder, probe, args.raw, args.preset))
    except (OSError, KeyError, ValueError, ZeroDivisionError, subprocess.TimeoutExpired) as exc:
        parser.exit(2, f"无法准备视频：{exc}\n")


if __name__ == "__main__":
    main()
