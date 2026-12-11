"""转码并核验 PPT 背景视频和静态首帧。"""
from __future__ import annotations

import argparse
from fractions import Fraction
import json
from pathlib import Path
import shutil
import subprocess
import sys
from tempfile import TemporaryDirectory, TemporaryFile

sys.path.append(str(Path(__file__).resolve().parents[1] / "morph"))
from common import emit, protect_output

DEFAULT_PRESET = "720p60"
HIGH_QUALITY_PRESET = "1080p120-hq"
PRESETS = {
    DEFAULT_PRESET: ((1280, 720), 60, 40, 2000),
    "1080p120": ((1920, 1080), 120, 51, 3000),
    HIGH_QUALITY_PRESET: ((1920, 1080), 120, 51, 16000),
    # 2K 60fps 宏块速率 864,000 MB/s 严格落在 H.264 Level 5.1 (983,040 MB/s) 安全线内
    "1440p60": ((2560, 1440), 60, 51, 14000),
}
POSTER = (1920, 1080)
POSTER_2K = (2560, 1440)
HIGH_QUALITY_PRESETS = {HIGH_QUALITY_PRESET, "1440p60"}
MAX_BYTES = 1_500_000
HIGH_QUALITY_MAX_BYTES = 10_000_000
ENCODER = ("-c:v", "libx264", "-preset", "medium", "-tune", "fastdecode",
           "-profile:v", "main", "-pix_fmt", "yuv420p", "-bf", "0", "-weightp", "1",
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


def encode_frames(args, frames, frame_bytes):
    with TemporaryFile() as errors:
        process = subprocess.Popen([str(arg) for arg in args], stdin=subprocess.PIPE,
                                   stdout=subprocess.DEVNULL, stderr=errors)
        count = 0
        pipe_broke = False
        try:
            try:
                with process.stdin as sink:
                    for frame in frames:
                        if memoryview(frame).nbytes != frame_bytes:
                            raise ValueError("生成的 RGB 帧尺寸不正确。")
                        sink.write(frame)
                        count += 1
            except BrokenPipeError:
                pipe_broke = True
            status = process.wait(timeout=120)
        finally:
            if process.poll() is None:
                process.kill()
                process.wait()
        if status or pipe_broke or not count:
            errors.seek(0)
            detail = errors.read().decode("utf-8", errors="replace").strip()
            raise ValueError(detail[-900:] or "无法完整写入生成的视频帧。")
    return count


def verify_frame_clock(path, ffprobe, fps, expected):
    info = json.loads(command(ffprobe, "-v", "error", "-select_streams", "v:0",
                              "-show_frames", "-show_streams",
                              "-show_entries", "stream=time_base,duration_ts:frame=best_effort_timestamp",
                              "-of", "json", path))
    stream = info["streams"][0]
    tick = Fraction(stream["time_base"])
    step = 1 / (fps * tick)
    times = [int(frame["best_effort_timestamp"]) for frame in info.get("frames", [])]
    if (len(times) != expected or any(value != i * step for i, value in enumerate(times))
            or int(stream["duration_ts"]) != expected * step):
        raise ValueError(f"生成视频应包含 {expected} 帧，时间戳须连续且严格符合 {fps} fps。")
    return {"frames": expected, "seconds": expected / fps}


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


def inspect_video(path, ffprobe, preset=None):
    length = path.stat().st_size
    if length >= HIGH_QUALITY_MAX_BYTES:
        raise ValueError(f"背景视频 {length} 字节，须小于 10 MB。")
    report = json.loads(command(ffprobe, "-v", "error", "-show_streams", "-show_format", "-of", "json", path))
    streams = report["streams"]
    if len(streams) != 1 or streams[0].get("codec_type") != "video":
        raise ValueError("背景视频须只有一条视频流。")
    stream = streams[0]
    size = (stream.get("width"), stream.get("height"))
    matching = [name for name, settings in PRESETS.items() if settings[0] == size]
    if not matching or (preset is not None and preset not in matching):
        raise ValueError(f"不支持 {size[0]}×{size[1]} 背景视频，可用档位为 {', '.join(PRESETS)}。")
    rate = int(stream.get("bit_rate") or report["format"].get("bit_rate") or 0)
    if preset is None:
        preset = matching[0] if length < MAX_BYTES and rate <= PRESETS[matching[0]][3] * 1000 else matching[-1]
    _, fps, level, max_kbps = PRESETS[preset]
    byte_limit = HIGH_QUALITY_MAX_BYTES if preset in HIGH_QUALITY_PRESETS else MAX_BYTES
    required = {"codec_name": "h264", "profile": "Main", "level": level, "pix_fmt": "yuv420p", "has_b_frames": 0}
    wrong = [field for field, value in required.items() if stream.get(field) != value]
    if Fraction(stream["avg_frame_rate"]) != fps or Fraction(stream["r_frame_rate"]) != fps:
        wrong.append("fps")
    if not 0 < rate <= max_kbps * 1000:
        wrong.append(f"bit_rate={rate}，要求 1–{max_kbps * 1000} bps")
    if length >= byte_limit:
        wrong.append(f"文件须小于 {byte_limit} 字节")
    if "mp4" not in report["format"]["format_name"].split(",") or not faststart(path.read_bytes()):
        wrong.append("mp4_faststart")
    if wrong:
        raise ValueError(f"视频不符合 {preset} 编码要求（{', '.join(wrong)}）。请用 video.py 重新转码。")
    return {"preset": preset, "bytes": length, "video_bit_rate": rate, "fps": fps, "size": list(size),
            "profile": "Main", "level": level, "b_frames": 0, "audio_streams": 0, "faststart": True}


def first_frame(clip, frame, ffmpeg, size=POSTER):
    pw, ph = size
    command(ffmpeg, "-nostdin", "-v", "error", "-i", clip, "-frames:v", "1", "-vf",
            f"scale={pw}:{ph}:flags=lanczos", frame)


def _srgb_luma(r: float, g: float, b: float) -> float:
    def _lin(c: float) -> float:
        v = c / 255.0
        return v / 12.92 if v <= 0.04045 else ((v + 0.055) / 1.055) ** 2.4
    return 0.2126 * _lin(r) + 0.7152 * _lin(g) + 0.0722 * _lin(b)


def audit_video_frames_contrast(
    video_path: Path,
    ffmpeg: str,
    ffprobe: str,
    *,
    text_box_norm: tuple[float, float, float, float] = (0.06, 0.25, 0.42, 0.50),
    text_hex: str = "#FFFFFF",
    min_ratio: float = 4.5,
) -> dict:
    """抽取视频首/中/末（10%/50%/90%）三帧，核验文字口袋区 P90 亮斑的 WCAG 对比度，杜绝后半段白浪/雪雾吞字。"""
    from PIL import Image

    info = json.loads(command(ffprobe, "-v", "error", "-show_entries", "format=duration", "-of", "json", video_path))
    dur = max(0.2, float((info.get("format") or {}).get("duration") or 1.0))
    hx = text_hex.strip().lstrip("#")
    tr, tg, tb = int(hx[0:2], 16), int(hx[2:4], 16), int(hx[4:6], 16)
    l_txt = _srgb_luma(tr, tg, tb)
    bx, by, bw, bh = text_box_norm

    frames_report = []
    worst_ratio = 21.0
    with TemporaryDirectory(prefix=".yf-vid-wcag-") as tmp:
        tmp_dir = Path(tmp)
        for tag, frac in (("start", 0.10), ("mid", 0.50), ("end", 0.90)):
            ts = round(max(0.0, min(dur - 0.05, dur * frac)), 3)
            out_png = tmp_dir / f"{tag}.png"
            command(ffmpeg, "-nostdin", "-v", "error", "-ss", str(ts), "-i", video_path, "-frames:v", "1", out_png)
            with Image.open(out_png) as im:
                rgb = im.convert("RGB")
                iw, ih = rgb.size
                x0, y0 = max(0, round(iw * bx)), max(0, round(ih * by))
                x1, y1 = min(iw, max(x0 + 4, round(iw * (bx + bw)))), min(ih, max(y0 + 4, round(ih * (by + bh))))
                crop = rgb.crop((x0, y0, x1, y1))
                crop.thumbnail((120, 120), Image.Resampling.BILINEAR)
                pixels = crop.get_flattened_data() if hasattr(crop, "get_flattened_data") else crop.getdata()
                lumas = sorted(_srgb_luma(r, g, b) for r, g, b in pixels)
            # 浅色字盯 P90 最亮区防白浪吞字，深色字盯 P10 最暗区防黑影吞字
            probe_luma = lumas[int((len(lumas) - 1) * (0.90 if l_txt >= 0.5 else 0.10))]
            hi, lo = (l_txt, probe_luma) if l_txt >= probe_luma else (probe_luma, l_txt)
            ratio = round((hi + 0.05) / (lo + 0.05), 2)
            worst_ratio = min(worst_ratio, ratio)
            frames_report.append({"frame": tag, "time_s": ts, "contrast": ratio, "ok": ratio >= min_ratio})

    passed = all(item["ok"] for item in frames_report)
    rec_scrim = 0.0 if passed else round(min(0.68, max(0.36, 0.72 - worst_ratio * 0.08)), 2)
    return {
        "ok": passed, "min_ratio": min_ratio, "worst_contrast": worst_ratio,
        "recommended_scrim_left": rec_scrim, "frames": frames_report,
    }


def build_left_scrim_png(path: Path, size: tuple[int, int], peak_alpha: float = 0.56,
                         color: tuple[int, int, int] = (7, 13, 20), span: float = 0.58) -> Path:
    """生成三段平滑左羽化透明渐变 PNG，预烘焙进 1080p 120fps 视频帧以实现零前景重绘开销。"""
    from PIL import Image

    width, height = size
    peak = max(0.0, min(0.92, float(peak_alpha)))
    limit = max(0.15, min(0.95, float(span)))
    row = []
    for x in range(width):
        t = x / max(1, width - 1)
        if t >= limit:
            a = 0
        else:
            u = t / limit
            # 三次平滑衰减，确保右边缘零刀切缝
            smooth = (1.0 - u) ** 2 * (1.0 + 0.5 * u)
            a = round(255 * peak * min(1.0, smooth))
        row.append((*color, a))
    strip = Image.new("RGBA", (width, 1))
    strip.putdata(row)
    strip.resize((width, height), Image.Resampling.NEAREST).save(path, format="PNG")
    return path


def prepare(source, out, poster, ffmpeg, ffprobe, raw=False, preset=DEFAULT_PRESET, *, frames=None,
            scrim_left: float = 0.0, scrim_color: str = "070D14", poster_2k: bool = False):
    if frames is not None and not (source == "-" and raw):
        raise ValueError("生成帧须使用 RGB24 标准输入。")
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
    if preset in HIGH_QUALITY_PRESETS:
        # 短片开始的缓冲余量也会抬高平均码率，给高画质验收上限留出空间。
        crf, vbv_start, peak_kbps, buffer_kb = "18", "0.5", min(12000, max_kbps), min(12000, max_kbps)
    else:
        crf, vbv_start, peak_kbps, buffer_kb = "23", "0.1", max_kbps, 2 * max_kbps
    quality_flags = ("-crf", crf, "-x264-params", f"vbv-init={vbv_start}")
    format_flags = ("-level:v", f"{level // 10}.{level % 10}", "-maxrate", f"{peak_kbps}k",
                    "-bufsize", f"{buffer_kb}k", "-g", str(fps // 2))
    with TemporaryDirectory(dir=out.parent, prefix=".yf-video-") as scratch:
        scratch = Path(scratch)
        clip, frame = scratch / "video.mp4", scratch / "poster.png"
        base_vf = (f"fps={fps},scale={width}:{height}:force_original_aspect_ratio=increase:out_range=tv:"
                   f"out_color_matrix=bt709,crop={width}:{height},setsar=1")
        if scrim_left and float(scrim_left) > 0.01:
            hex_c = scrim_color.lstrip("#")
            rgb = (int(hex_c[0:2], 16), int(hex_c[2:4], 16), int(hex_c[4:6], 16))
            scrim_png = build_left_scrim_png(scratch / "scrim.png", (width, height), float(scrim_left), rgb)
            fc = f"[0:v]{base_vf}[bg];[bg][1:v]overlay=0:0:format=auto[v]"
            args = (ffmpeg, "-nostdin", "-v", "error", *raw_flags, "-i", source, "-i", scrim_png,
                    "-filter_complex", fc, "-map", "[v]", *ENCODER, *quality_flags, *format_flags, clip)
        else:
            args = (ffmpeg, "-nostdin", "-v", "error", *raw_flags, "-i", source, "-map", "0:v:0",
                    "-vf", base_vf, *ENCODER, *quality_flags, *format_flags, clip)
        count = None
        if frames is None:
            command(*args)
        else:
            count = encode_frames(args, frames, width * height * 3)
        receipt = inspect_video(clip, ffprobe, preset)
        if count is not None:
            receipt.update(verify_frame_clock(clip, ffprobe, fps, count))
        poster_size = POSTER_2K if (poster_2k or preset == "1440p60") else POSTER
        first_frame(clip, frame, ffmpeg, size=poster_size)
        shutil.copyfile(frame, poster)
        clip.replace(out)
    return {"output": str(out), "poster": str(poster), "poster_size": list(poster_size),
            "scrim_left": float(scrim_left or 0.0), **receipt}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--in", dest="source", required=True)
    parser.add_argument("--out", type=Path, required=True)
    parser.add_argument("--poster", type=Path, required=True)
    parser.add_argument("--ffmpeg")
    parser.add_argument("--ffprobe")
    parser.add_argument("--preset", choices=PRESETS, default=DEFAULT_PRESET,
                        help="视频档位，可选 720p60 / 1080p120 / 1080p120-hq / 1440p60")
    parser.add_argument("--raw", action="store_true", help="输入为所选档位对应尺寸及帧率的 RGB24 原始帧")
    parser.add_argument("--poster-2k", action="store_true", help="输出 2560x1440 真 2K 首帧静图（1440p60 自动启用）")
    parser.add_argument("--scrim-left", type=float, default=0.0,
                        help="在视频帧内预烘焙左羽化渐隐暗角峰值不透明度（如 0.56），120fps 零前景重绘")
    parser.add_argument("--scrim-color", default="070D14", help="预烘焙暗角十六进制底色")
    parser.add_argument("--audit-text-box", help="可选：归一化文字口袋 x,y,w,h（如 0.06,0.25,0.42,0.50），核验首/中/末3帧 WCAG 对比度")
    parser.add_argument("--audit-text-color", default="#FFFFFF", help="文字口袋检测前景色（默认 #FFFFFF）")
    args = parser.parse_args()
    try:
        encoder = binary("ffmpeg", args.ffmpeg)
        probe = binary("ffprobe", args.ffprobe, encoder)
        receipt = prepare(args.source, args.out, args.poster, encoder, probe, args.raw, args.preset,
                          scrim_left=args.scrim_left, scrim_color=args.scrim_color, poster_2k=args.poster_2k)
        if args.audit_text_box:
            box = tuple(float(v) for v in args.audit_text_box.split(","))
            if len(box) != 4:
                raise ValueError("--audit-text-box 需要 4 个逗号分隔的 0-1 归一化坐标。")
            receipt["wcag_3frame_audit"] = audit_video_frames_contrast(
                args.out, encoder, probe, text_box_norm=box, text_hex=args.audit_text_color,
            )
        emit(receipt)
    except (OSError, KeyError, ValueError, ZeroDivisionError, subprocess.TimeoutExpired) as exc:
        parser.exit(2, f"无法准备视频：{exc}\n")


if __name__ == "__main__":
    main()
