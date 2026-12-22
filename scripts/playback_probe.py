#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""yf-ppt (v4.7.0) 桌面 F5 真机放映帧率与黑闪/掉帧实测探针模块。

采用双轨架构：
1. 离线确定性视频分析：纯标准库解析 ffprobe/ffmpeg 原始灰度帧流（零第三方依赖）；
2. Windows 真机采集：支持 PowerPoint (`PowerPoint.Application`) 与 WPS (`KWPP.Application`) COM 放映，
   录屏支持高刷 Windows Desktop Duplication (`ddagrab`, 最高 120fps) 与通用 `gdigrab` 自动降级，并严格隔离清理本次新建进程。
"""

from __future__ import annotations

import argparse
import json
import math
import os
import re
import shutil
import statistics
import subprocess
import sys
import tempfile
import time
from pathlib import Path
from typing import Any

# 常见 Windows FFmpeg 可执行文件候选路径（避免硬编码本机用户名）
_WINDOWS_FFMPEG_CANDIDATES: tuple[str, ...] = (
    str(Path.home() / "AppData" / "Local" / "Filee" / "engines" / "ffmpeg" / "bin" / "ffmpeg.exe"),
    r"C:\ffmpeg\bin\ffmpeg.exe",
    r"C:\Program Files\ffmpeg\bin\ffmpeg.exe",
    r"C:\Program Files (x86)\ffmpeg\bin\ffmpeg.exe",
)

_WINDOWS_FFPROBE_CANDIDATES: tuple[str, ...] = (
    str(Path.home() / "AppData" / "Local" / "Filee" / "engines" / "ffmpeg" / "bin" / "ffprobe.exe"),
    r"C:\ffmpeg\bin\ffprobe.exe",
    r"C:\Program Files\ffmpeg\bin\ffprobe.exe",
    r"C:\Program Files (x86)\ffmpeg\bin\ffprobe.exe",
)


def _resolve_existing_file(path_str: str | None) -> str | None:
    """验证路径是否存在且为文件。"""
    if not path_str:
        return None
    cleaned = path_str.strip().strip('"')
    if not cleaned:
        return None
    candidate = Path(cleaned)
    if candidate.is_file():
        return str(candidate)
    return None


def _parse_ratio(value: str | None) -> float:
    """安全解析 ffprobe 返回的有理数帧率字符串（如 '30000/1001' 或 '30/1'）。"""
    if not value or not isinstance(value, str):
        return 0.0
    text = value.strip()
    if not text or text == "0/0":
        return 0.0
    if "/" in text:
        parts = text.split("/", 1)
        try:
            num = float(parts[0])
            den = float(parts[1])
            if den <= 0.0:
                return 0.0
            result = num / den
            return result if math.isfinite(result) and result > 0.0 else 0.0
        except ValueError:
            return 0.0
    try:
        result = float(text)
        return result if math.isfinite(result) and result > 0.0 else 0.0
    except ValueError:
        return 0.0


def find_ffmpeg_bins() -> tuple[str | None, str | None]:
    """查找可用的 ffmpeg 与 ffprobe 可执行文件路径。

    优先级：环境变量 YF_PPT_FFMPEG / YF_PPT_FFPROBE -> PATH -> Windows 常见路径。
    """
    ffmpeg_bin = _resolve_existing_file(os.environ.get("YF_PPT_FFMPEG"))
    ffprobe_bin = _resolve_existing_file(os.environ.get("YF_PPT_FFPROBE"))

    if not ffmpeg_bin:
        ffmpeg_bin = shutil.which("ffmpeg")
    if not ffprobe_bin:
        ffprobe_bin = shutil.which("ffprobe")

    if not ffmpeg_bin:
        for candidate in _WINDOWS_FFMPEG_CANDIDATES:
            found = _resolve_existing_file(candidate)
            if found:
                ffmpeg_bin = found
                break

    if not ffprobe_bin:
        for candidate in _WINDOWS_FFPROBE_CANDIDATES:
            found = _resolve_existing_file(candidate)
            if found:
                ffprobe_bin = found
                break

    # 若找到其中一个，尝试在同级目录推导另一个
    exe_suffix = ".exe" if sys.platform == "win32" else ""
    if ffmpeg_bin and not ffprobe_bin:
        sibling = Path(ffmpeg_bin).parent / f"ffprobe{exe_suffix}"
        if sibling.is_file():
            ffprobe_bin = str(sibling)
    elif ffprobe_bin and not ffmpeg_bin:
        sibling = Path(ffprobe_bin).parent / f"ffmpeg{exe_suffix}"
        if sibling.is_file():
            ffmpeg_bin = str(sibling)

    return ffmpeg_bin, ffprobe_bin


def _probe_video_metadata(ffprobe_bin: str, video_path: Path) -> dict[str, Any]:
    """调用 ffprobe 读取视频流的基础帧率、帧数和时长。"""
    cmd = [
        ffprobe_bin,
        "-v",
        "error",
        "-select_streams",
        "v:0",
        "-show_entries",
        "stream=r_frame_rate,avg_frame_rate,nb_frames,duration",
        "-of",
        "json",
        str(video_path),
    ]
    proc = subprocess.run(
        cmd,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        check=False,
    )
    if proc.returncode != 0:
        raise RuntimeError(f"ffprobe 执行失败 (code={proc.returncode}): {proc.stderr.strip()}")

    data = json.loads(proc.stdout or "{}")
    streams = data.get("streams") or []
    stream = streams[0] if streams else {}

    nominal_fps = _parse_ratio(stream.get("r_frame_rate"))
    avg_fps = _parse_ratio(stream.get("avg_frame_rate"))

    duration_raw = stream.get("duration")
    try:
        duration_sec = float(duration_raw) if duration_raw is not None else 0.0
    except (TypeError, ValueError):
        duration_sec = 0.0

    nb_frames_raw = stream.get("nb_frames")
    try:
        nb_frames = int(nb_frames_raw) if nb_frames_raw is not None else 0
    except (TypeError, ValueError):
        nb_frames = 0

    if nominal_fps <= 0.0:
        nominal_fps = avg_fps
    if avg_fps <= 0.0:
        avg_fps = nominal_fps

    return {
        "nominal_fps": nominal_fps,
        "avg_fps": avg_fps,
        "duration_sec": duration_sec if math.isfinite(duration_sec) and duration_sec > 0.0 else 0.0,
        "nb_frames": max(0, nb_frames),
    }


def _compute_frame_mad(prev_frame: bytes, curr_frame: bytes) -> float:
    """纯标准库计算两帧灰度 bytes 的平均绝对像素差 (MAD, 0..255)。"""
    length = len(curr_frame)
    if length == 0 or len(prev_frame) != length:
        return 0.0
    total_diff = 0
    for a, b in zip(prev_frame, curr_frame):
        total_diff += a - b if a >= b else b - a
    return total_diff / length


def _extract_transitions(
    mads: list[float],
    stream_fps: float,
    *,
    motion_threshold: float = 0.8,
    duplicate_threshold: float = 0.15,
    merge_gap_frames: int = 2,
) -> tuple[list[dict[str, Any]], float, float]:
    """根据相邻帧 MAD 序列识别连续动态过渡段、有效刷新帧率与掉帧占比。"""
    if not mads or stream_fps <= 0.0:
        return [], 0.0, 0.0

    # mads[i] 表示 frame[i] 与 frame[i+1] 的差异
    raw_segments: list[list[int]] = []
    in_motion = False
    seg_start = 0
    quiet_run = 0

    for idx, mad in enumerate(mads):
        if mad >= motion_threshold:
            if not in_motion:
                in_motion = True
                seg_start = idx
            quiet_run = 0
        else:
            if in_motion:
                quiet_run += 1
                if quiet_run > merge_gap_frames:
                    seg_end = idx - quiet_run
                    if seg_end >= seg_start:
                        raw_segments.append([seg_start, seg_end])
                    in_motion = False
                    quiet_run = 0

    if in_motion:
        seg_end = len(mads) - 1 - quiet_run
        if seg_end >= seg_start:
            raw_segments.append([seg_start, seg_end])

    transitions: list[dict[str, Any]] = []
    total_motion_duration = 0.0
    total_changed_frames = 0
    total_transition_pairs = 0
    total_duplicate_pairs = 0

    for start_idx, end_idx in raw_segments:
        span_mads = mads[start_idx : end_idx + 1]
        pair_count = len(span_mads)
        if pair_count <= 0:
            continue
        duration_sec = pair_count / stream_fps
        peak_mad = max(span_mads)
        # 过滤桌面光标/放映底栏淡出等极短微弱抖动（< 0.12s 且幅值 < 1.5），保留真实翻页过渡段
        if duration_sec < 0.12 and peak_mad < 1.5:
            continue
        dup_count = sum(1 for val in span_mads if val < duplicate_threshold)
        changed_count = pair_count - dup_count
        eff_fps = (changed_count / duration_sec) if duration_sec > 0.0 else 0.0

        total_motion_duration += duration_sec
        total_changed_frames += changed_count
        total_transition_pairs += pair_count
        total_duplicate_pairs += dup_count

        transitions.append(
            {
                "index": len(transitions) + 1,
                "start_sec": round(start_idx / stream_fps, 3),
                "end_sec": round((end_idx + 1) / stream_fps, 3),
                "duration_sec": round(duration_sec, 3),
                "effective_fps": round(eff_fps, 2),
                "peak_mad": round(peak_mad, 3),
            }
        )

    overall_eff_fps = (
        (total_changed_frames / total_motion_duration)
        if total_motion_duration > 0.0
        else 0.0
    )
    dropped_ratio = (
        (total_duplicate_pairs / total_transition_pairs)
        if total_transition_pairs > 0
        else 0.0
    )
    return transitions, overall_eff_fps, dropped_ratio


def _classify_verdict(
    *,
    detected_transitions: int,
    effective_motion_fps: float,
    dropped_frame_ratio: float,
    black_flash_frames: int,
    white_flash_frames: int,
) -> str:
    """根据实测动态帧率、掉帧率和黑/白闪帧判定放映流畅度等级。"""
    if detected_transitions == 0:
        return "static"
    if (
        black_flash_frames > 0
        or white_flash_frames > 0
        or dropped_frame_ratio >= 0.35
        or effective_motion_fps < 15.0
    ):
        return "janky"
    if dropped_frame_ratio >= 0.15 or effective_motion_fps < 24.0:
        return "moderate"
    return "smooth"


def analyze_recording_video(
    video_path: Path | str,
    *,
    expected_transitions: int | None = None,
    sample_width: int = 160,
    sample_height: int = 90,
) -> dict[str, Any]:
    """离线分析录屏视频，返回帧率、掉帧率、黑闪/白闪及翻页过渡段遥测字典。"""
    path = Path(video_path)
    if not path.is_file():
        return {
            "ok": False,
            "status": "unmeasured",
            "reason": f"视频文件不存在: {path}",
            "video_path": str(path),
            "measured_fps": None,
        }

    ffmpeg_bin, ffprobe_bin = find_ffmpeg_bins()
    if not ffmpeg_bin or not ffprobe_bin:
        return {
            "ok": False,
            "status": "unmeasured",
            "reason": "未找到 ffmpeg 或 ffprobe 可执行文件（可通过 YF_PPT_FFMPEG / YF_PPT_FFPROBE 指定）。",
            "video_path": str(path),
            "measured_fps": None,
        }

    width = max(16, int(sample_width))
    height = max(16, int(sample_height))
    frame_size = width * height

    try:
        meta = _probe_video_metadata(ffprobe_bin, path)
    except Exception as exc:
        return {
            "ok": False,
            "status": "unmeasured",
            "reason": f"读取视频元数据失败: {exc}",
            "video_path": str(path),
            "measured_fps": None,
        }

    cmd = [
        ffmpeg_bin,
        "-v",
        "error",
        "-i",
        str(path),
        "-vf",
        f"scale={width}:{height},format=gray",
        "-f",
        "rawvideo",
        "pipe:1",
    ]

    proc = subprocess.Popen(
        cmd,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
    )
    assert proc.stdout is not None
    assert proc.stderr is not None

    mean_lumas: list[float] = []
    mads: list[float] = []
    prev_frame: bytes | None = None
    frame_count = 0

    try:
        while True:
            raw = proc.stdout.read(frame_size)
            if not raw or len(raw) < frame_size:
                break
            mean_luma = sum(raw) / frame_size
            mean_lumas.append(mean_luma)
            if prev_frame is not None:
                mads.append(_compute_frame_mad(prev_frame, raw))
            prev_frame = raw
            frame_count += 1
    finally:
        proc.stdout.close()
        stderr_bytes = proc.stderr.read()
        proc.stderr.close()
        return_code = proc.wait()

    if return_code != 0 and frame_count == 0:
        err_text = stderr_bytes.decode("utf-8", errors="replace").strip()
        return {
            "ok": False,
            "status": "unmeasured",
            "reason": f"ffmpeg 抽帧失败 (code={return_code}): {err_text}",
            "video_path": str(path),
            "measured_fps": None,
        }

    if frame_count == 0:
        return {
            "ok": False,
            "status": "unmeasured",
            "reason": "视频未解码出任何有效帧。",
            "video_path": str(path),
            "measured_fps": None,
        }

    # 统计黑闪帧与白闪帧：需与前后至少一帧非极端亮度形成骤降/骤升
    black_flash_frames = 0
    white_flash_frames = 0
    for idx, luma in enumerate(mean_lumas):
        prev_luma = mean_lumas[idx - 1] if idx > 0 else luma
        next_luma = mean_lumas[idx + 1] if idx + 1 < frame_count else luma
        if luma < 8.0 and (prev_luma >= 20.0 or next_luma >= 20.0):
            black_flash_frames += 1
        elif luma > 248.0 and (prev_luma <= 235.0 or next_luma <= 235.0):
            white_flash_frames += 1

    duration_sec = meta["duration_sec"]
    avg_fps = meta["avg_fps"]
    nominal_fps = meta["nominal_fps"]

    if duration_sec <= 0.0 and avg_fps > 0.0:
        duration_sec = frame_count / avg_fps
    stream_fps = avg_fps if avg_fps > 0.0 else ((frame_count / duration_sec) if duration_sec > 0.0 else 0.0)
    if nominal_fps <= 0.0:
        nominal_fps = stream_fps

    transitions, eff_motion_fps, dropped_ratio = _extract_transitions(mads, stream_fps)
    detected_transitions = len(transitions)

    if detected_transitions > 0:
        measured_fps = eff_motion_fps
    else:
        measured_fps = stream_fps
        eff_motion_fps = stream_fps

    verdict = _classify_verdict(
        detected_transitions=detected_transitions,
        effective_motion_fps=eff_motion_fps,
        dropped_frame_ratio=dropped_ratio,
        black_flash_frames=black_flash_frames,
        white_flash_frames=white_flash_frames,
    )

    result: dict[str, Any] = {
        "ok": True,
        "status": "measured",
        "video_path": str(path),
        "duration_sec": round(duration_sec, 3),
        "frame_count": frame_count,
        "nominal_fps": round(nominal_fps, 2),
        "measured_fps": round(measured_fps, 2),
        "effective_motion_fps": round(eff_motion_fps, 2),
        "dropped_frame_ratio": round(dropped_ratio, 4),
        "black_flash_frames": black_flash_frames,
        "white_flash_frames": white_flash_frames,
        "detected_transitions": detected_transitions,
        "transitions": transitions,
        "verdict": verdict,
    }
    if expected_transitions is not None:
        result["expected_transitions"] = max(0, int(expected_transitions))
    if transitions:
        result["mean_transition_sec"] = round(
            statistics.fmean(t["duration_sec"] for t in transitions), 3
        )
    return result


HOST_CHOICES: tuple[str, ...] = ("auto", "powerpoint", "wps")
CAPTURE_CHOICES: tuple[str, ...] = ("auto", "ddagrab", "gdigrab")
_HOST_SPECS: dict[str, tuple[str, str]] = {
    "powerpoint": ("PowerPoint.Application", "POWERPNT"),
    "wps": ("KWPP.Application", "wpp"),
}


def _probe_windows_progid(prog_id: str) -> bool:
    if sys.platform != "win32":
        return False
    try:
        import winreg

        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, prog_id):
            return True
    except OSError:
        return False


def detect_ffmpeg_ddagrab(ffmpeg_bin: str | None) -> bool:
    """探测本地 ffmpeg 是否内置 Windows Desktop Duplication (ddagrab) 高刷滤镜。"""
    if sys.platform != "win32" or not ffmpeg_bin:
        return False
    try:
        proc = subprocess.run(
            [ffmpeg_bin, "-hide_banner", "-filters"],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=6,
            check=False,
        )
        return proc.returncode == 0 and ("ddagrab" in (proc.stdout or ""))
    except (OSError, subprocess.SubprocessError):
        return False


def _resolve_host_candidates(host: str) -> list[str]:
    req = str(host or "auto").strip().lower()
    if req not in HOST_CHOICES:
        raise ValueError(f"不支持的 host 类型: {host!r}（可选: {HOST_CHOICES}）")
    if req != "auto":
        return [req]
    cands: list[str] = []
    if _probe_windows_progid("PowerPoint.Application"):
        cands.append("powerpoint")
    if _probe_windows_progid("KWPP.Application") or _probe_windows_progid("Kwpp.Application"):
        cands.append("wps")
    return cands or ["powerpoint"]


def _resolve_capture_candidates(capture: str, ffmpeg_bin: str | None, fps: int) -> list[str]:
    req = str(capture or "auto").strip().lower()
    if req not in CAPTURE_CHOICES:
        raise ValueError(f"不支持的 capture 类型: {capture!r}（可选: {CAPTURE_CHOICES}）")
    if req == "gdigrab":
        return ["gdigrab"]
    has_dda = detect_ffmpeg_ddagrab(ffmpeg_bin)
    if req == "ddagrab":
        return ["ddagrab", "gdigrab"] if has_dda else ["gdigrab"]
    # auto 模式：优先在 >30fps 或具备 ddagrab 硬件桌面复制时尝试 ddagrab，并保留 gdigrab 兜底
    if has_dda and fps > 30:
        return ["ddagrab", "gdigrab"]
    return ["gdigrab"]


def _ps_single_quote(value: str) -> str:
    """转义 PowerShell 单引号字符串。"""
    return "'" + value.replace("'", "''") + "'"


def _build_windows_probe_script(
    *,
    pptx_path: Path,
    out_mp4: Path,
    ffmpeg_bin: str,
    step_interval_sec: float,
    fps: int,
    max_slides: int,
    host: str = "powerpoint",
    capture: str = "gdigrab",
) -> str:
    """构造无侵入 PowerPoint/WPS COM 放映 + ffmpeg (ddagrab/gdigrab) 录屏 PowerShell 脚本。"""
    step_ms = max(200, int(round(step_interval_sec * 1000)))
    max_slides_val = max(1, int(max_slides))
    fps_val = max(5, min(120, int(fps)))
    host_key = host if host in _HOST_SPECS else "powerpoint"
    prog_id, proc_name = _HOST_SPECS[host_key]
    cap_key = capture if capture in ("ddagrab", "gdigrab") else "gdigrab"

    if cap_key == "ddagrab":
        ff_args_line = (
            "  $ddaGraph = ('ddagrab=framerate=' + $fps.ToString() + ':draw_mouse=0,hwdownload,format=bgra')\n"
            "  $ffArgs = @('-y', '-v', 'error', '-f', 'lavfi', '-i', $ddaGraph, '-t', $totalSec.ToString(), "
            "'-vf', 'format=yuv420p', '-c:v', 'libx264', '-preset', 'ultrafast', '-tune', 'zerolatency', $outMp4)"
        )
    else:
        ff_args_line = (
            "  $ffArgs = @('-y', '-v', 'error', '-f', 'gdigrab', '-framerate', $fps.ToString(), '-i', 'desktop', "
            "'-t', $totalSec.ToString(), '-pix_fmt', 'yuv420p', '-c:v', 'libx264', '-preset', 'ultrafast', $outMp4)"
        )

    lines = [
        "$ErrorActionPreference = 'Stop'",
        f"$pptxPath = {_ps_single_quote(str(pptx_path.resolve()))}",
        f"$outMp4 = {_ps_single_quote(str(out_mp4.resolve()))}",
        f"$ffmpegBin = {_ps_single_quote(ffmpeg_bin)}",
        f"$progId = {_ps_single_quote(prog_id)}",
        f"$procName = {_ps_single_quote(proc_name)}",
        f"$stepMs = {step_ms}",
        f"$fps = {fps_val}",
        f"$maxSlides = {max_slides_val}",
        "$existingPids = @(Get-Process -Name $procName -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)",
        "$pptApp = $null",
        "$pres = $null",
        "$showWin = $null",
        "$ffProc = $null",
        "$spawnedPids = @()",
        "try {",
        "  $pptApp = New-Object -ComObject $progId",
        "  $afterPids = @(Get-Process -Name $procName -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)",
        "  $spawnedPids = @($afterPids | Where-Object { $existingPids -notcontains $_ })",
        "  try { $pptApp.Visible = -1 } catch {}",
        "  try { $pptApp.DisplayAlerts = 1 } catch {}",
        "  $pres = $pptApp.Presentations.Open($pptxPath, -1, 0, -1)",
        "  $totalSlides = [Math]::Min([int]$pres.Slides.Count, $maxSlides)",
        "  $steps = [Math]::Max(0, $totalSlides - 1)",
        "  $totalSec = [Math]::Ceiling((($steps + 1) * ($stepMs / 1000.0)) + 2.5)",
        "  $settings = $pres.SlideShowSettings",
        "  try { $settings.ShowType = 1 } catch {}",
        "  try { $settings.LoopUntilStopped = 0 } catch {}",
        "  $showWin = $settings.Run()",
        "  Start-Sleep -Milliseconds 700",
        ff_args_line,
        "  $ffErrLog = $outMp4 + '.ffmpeg.err.log'",
        "  $ffProc = Start-Process -FilePath $ffmpegBin -ArgumentList $ffArgs -NoNewWindow -PassThru -RedirectStandardError $ffErrLog",
        "  $null = $ffProc.Handle",
        "  Start-Sleep -Milliseconds $stepMs",
        "  for ($i = 0; $i -lt $steps; $i++) {",
        "    if ($showWin -ne $null -and $showWin.View -ne $null) { $showWin.View.Next() }",
        "    Start-Sleep -Milliseconds $stepMs",
        "  }",
        "  Start-Sleep -Milliseconds 500",
        "  if ($ffProc -ne $null -and -not $ffProc.HasExited) { $ffProc.WaitForExit([int](($totalSec + 5) * 1000)) | Out-Null }",
        "  if ($ffProc -ne $null -and $null -ne $ffProc.ExitCode -and $ffProc.ExitCode -ne 0) {",
        "    $ffErrTxt = if (Test-Path -LiteralPath $ffErrLog) { (Get-Content -LiteralPath $ffErrLog -Raw -ErrorAction SilentlyContinue) } else { '' }",
        "    throw ('ffmpeg exited with code ' + $ffProc.ExitCode + ': ' + $ffErrTxt)",
        "  }",
        "  if (Test-Path -LiteralPath $ffErrLog) { Remove-Item -LiteralPath $ffErrLog -Force -ErrorAction SilentlyContinue }",
        "  Write-Output ('YF_PPT_PROBE_SLIDES=' + $totalSlides)",
        "  Write-Output ('YF_PPT_PROBE_STEPS=' + $steps)",
        "} finally {",
        "  if ($ffProc -ne $null -and -not $ffProc.HasExited) { try { $ffProc.Kill() } catch {} }",
        "  if ($showWin -ne $null) { try { $showWin.View.Exit() } catch {} }",
        "  if ($pres -ne $null) { try { $pres.Close() } catch {} }",
        "  if ($pptApp -ne $null -and $spawnedPids.Count -gt 0) { try { $pptApp.Quit() } catch {} }",
        "  if ($pptApp -ne $null) { try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($pptApp) | Out-Null } catch {} }",
        "  if ($spawnedPids.Count -gt 0) {",
        "    Start-Sleep -Milliseconds 350",
        "    foreach ($spid in $spawnedPids) {",
        "      $stillAlive = Get-Process -Id $spid -ErrorAction SilentlyContinue",
        "      if ($stillAlive -ne $null) { try { Stop-Process -Id $spid -Force -ErrorAction SilentlyContinue } catch {} }",
        "    }",
        "  }",
        "}",
    ]
    return "\n".join(lines)


def probe_playback(
    pptx_path: Path | str,
    *,
    out_dir: Path | str | None = None,
    step_interval_sec: float = 1.6,
    fps: int = 30,
    max_slides: int = 8,
    keep_video: bool = False,
    host: str = "powerpoint",
    capture: str = "auto",
) -> dict[str, Any]:
    """在 Windows 桌面真实启动 PowerPoint 或 WPS F5 放映并录屏分析帧率与黑闪/掉帧。"""
    deck_path = Path(pptx_path)
    req_host = str(host or "powerpoint").strip().lower()
    req_capture = str(capture or "auto").strip().lower()
    if req_host not in HOST_CHOICES:
        raise ValueError(f"不支持的 host 类型: {host!r}（可选: {HOST_CHOICES}）")
    if req_capture not in CAPTURE_CHOICES:
        raise ValueError(f"不支持的 capture 类型: {capture!r}（可选: {CAPTURE_CHOICES}）")

    default_backend = f"{'powerpoint' if req_host == 'auto' else req_host}_com_{'gdigrab' if req_capture == 'auto' else req_capture}"
    if not deck_path.is_file():
        return {
            "ok": False,
            "status": "unmeasured",
            "reason": f"PPTX 文件不存在: {deck_path}",
            "measured_fps": None,
            "host_app": req_host,
            "capture_backend": req_capture,
            "backend": default_backend,
        }

    if sys.platform != "win32":
        return {
            "ok": False,
            "status": "unmeasured",
            "reason": f"当前平台 ({sys.platform}) 非 Windows，跳过桌面 COM 真机放映采集。",
            "measured_fps": None,
            "host_app": req_host,
            "capture_backend": req_capture,
            "backend": default_backend,
        }

    ffmpeg_bin, ffprobe_bin = find_ffmpeg_bins()
    if not ffmpeg_bin or not ffprobe_bin:
        return {
            "ok": False,
            "status": "unmeasured",
            "reason": "未找到 ffmpeg 或 ffprobe，无法执行桌面录屏分析。",
            "measured_fps": None,
            "host_app": req_host,
            "capture_backend": req_capture,
            "backend": default_backend,
        }

    ps_bin = shutil.which("powershell.exe") or shutil.which("powershell")
    if not ps_bin:
        return {
            "ok": False,
            "status": "unmeasured",
            "reason": "未找到 powershell.exe，无法驱动桌面 COM。",
            "measured_fps": None,
            "host_app": req_host,
            "capture_backend": req_capture,
            "backend": default_backend,
        }

    host_candidates = _resolve_host_candidates(req_host)
    capture_candidates = _resolve_capture_candidates(req_capture, ffmpeg_bin, int(fps))

    temp_dir_obj: tempfile.TemporaryDirectory[str] | None = None
    if out_dir is not None:
        work_dir = Path(out_dir)
        work_dir.mkdir(parents=True, exist_ok=True)
    else:
        temp_dir_obj = tempfile.TemporaryDirectory(prefix="yf_ppt_probe_")
        work_dir = Path(temp_dir_obj.name)

    last_error = "真机放映采集未成功。"
    last_host = host_candidates[0]
    last_cap = capture_candidates[0]
    out_mp4: Path | None = None
    try:
        for cur_host in host_candidates:
            for cur_cap in capture_candidates:
                last_host, last_cap = cur_host, cur_cap
                backend_tag = f"{cur_host}_com_{cur_cap}"
                timestamp = time.strftime("%Y%m%d_%H%M%S")
                out_mp4 = work_dir / f"{deck_path.stem}.{cur_host}.{cur_cap}.{timestamp}.mp4"
                ps_script = _build_windows_probe_script(
                    pptx_path=deck_path,
                    out_mp4=out_mp4,
                    ffmpeg_bin=ffmpeg_bin,
                    step_interval_sec=step_interval_sec,
                    fps=fps,
                    max_slides=max_slides,
                    host=cur_host,
                    capture=cur_cap,
                )
                timeout_sec = max(30.0, (max_slides + 2) * step_interval_sec + 30.0)
                ps_file = work_dir / f".yf_probe_{cur_host}_{cur_cap}_{timestamp}.ps1"
                try:
                    ps_file.write_bytes(("\ufeff" + ps_script + "\n").encode("utf-8"))
                    proc = subprocess.run(
                        [ps_bin, "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(ps_file)],
                        capture_output=True,
                        text=True,
                        encoding="utf-8",
                        errors="replace",
                        timeout=timeout_sec,
                        check=False,
                    )
                    stdout_text = proc.stdout or ""
                    stderr_text = proc.stderr or ""

                    if proc.returncode != 0:
                        last_error = f"{cur_host}/{cur_cap} COM 采集失败 (code={proc.returncode}): {stderr_text.strip() or stdout_text.strip()}"
                        continue

                    if not out_mp4.is_file() or out_mp4.stat().st_size == 0:
                        last_error = f"{cur_host}/{cur_cap} 录屏文件未生成或为空。"
                        continue

                    expected_steps: int | None = None
                    m_steps = re.search(r"YF_PPT_PROBE_STEPS=(\d+)", stdout_text)
                    if m_steps:
                        expected_steps = int(m_steps.group(1))

                    analysis = analyze_recording_video(out_mp4, expected_transitions=expected_steps)
                    analysis["host_app"] = cur_host
                    analysis["capture_backend"] = cur_cap
                    analysis["backend"] = backend_tag
                    analysis["pptx_path"] = str(deck_path)
                    analysis["playback_telemetry"] = {
                        "status": analysis.get("status"),
                        "host_app": cur_host,
                        "capture_backend": cur_cap,
                        "backend": backend_tag,
                        "measured_fps": analysis.get("measured_fps"),
                        "effective_motion_fps": analysis.get("effective_motion_fps"),
                        "dropped_frame_ratio": analysis.get("dropped_frame_ratio"),
                        "black_flash_frames": analysis.get("black_flash_frames"),
                        "white_flash_frames": analysis.get("white_flash_frames"),
                        "detected_transitions": analysis.get("detected_transitions"),
                        "verdict": analysis.get("verdict"),
                    }
                    if not keep_video and out_dir is None:
                        analysis["video_kept"] = False
                    else:
                        analysis["video_kept"] = keep_video or out_dir is not None
                        if not keep_video and out_mp4.is_file():
                            try:
                                out_mp4.unlink()
                                analysis["video_kept"] = False
                            except OSError:
                                pass
                    return analysis
                except subprocess.TimeoutExpired:
                    last_error = f"{cur_host}/{cur_cap} 真机放映采集超时（>{timeout_sec:.0f}s）。"
                except Exception as exc:
                    last_error = f"{cur_host}/{cur_cap} 真机放映采集异常: {exc}"
                finally:
                    try:
                        ps_file.unlink(missing_ok=True)
                    except OSError:
                        pass
        return {
            "ok": False,
            "status": "unmeasured",
            "reason": last_error,
            "measured_fps": None,
            "host_app": last_host,
            "capture_backend": last_cap,
            "backend": f"{last_host}_com_{last_cap}",
        }
    finally:
        if temp_dir_obj is not None:
            if keep_video and out_mp4 is not None and out_mp4.is_file():
                preserved = Path.cwd() / out_mp4.name
                try:
                    shutil.copy2(out_mp4, preserved)
                except OSError:
                    pass
            temp_dir_obj.cleanup()


def probe_powerpoint_playback(
    pptx_path: Path | str,
    *,
    out_dir: Path | str | None = None,
    step_interval_sec: float = 1.6,
    fps: int = 30,
    max_slides: int = 8,
    keep_video: bool = False,
) -> dict[str, Any]:
    """向后兼容入口：在 Windows 桌面启动 PowerPoint F5 放映并分析。"""
    return probe_playback(
        pptx_path,
        out_dir=out_dir,
        step_interval_sec=step_interval_sec,
        fps=fps,
        max_slides=max_slides,
        keep_video=keep_video,
        host="powerpoint",
        capture="gdigrab" if fps <= 30 else "auto",
    )


def merge_telemetry_into_report(
    report_path: Path | str, probe_result: dict[str, Any]
) -> dict[str, Any]:
    """将实测结果原子写入 deck.first-draft.json 的 playback_telemetry 字段（纯 LF UTF-8）。"""
    target = Path(report_path)
    if not target.is_file():
        raise FileNotFoundError(f"报告文件不存在: {target}")

    raw_text = target.read_text(encoding="utf-8-sig")
    report_data = json.loads(raw_text)
    if not isinstance(report_data, dict):
        raise ValueError("报告 JSON 根节点必须为对象。")

    telemetry = probe_result.get("playback_telemetry")
    if not isinstance(telemetry, dict):
        telemetry = probe_result
    report_data["playback_telemetry"] = telemetry

    serialized = json.dumps(report_data, ensure_ascii=False, indent=2) + "\n"
    tmp_path = target.with_suffix(target.suffix + ".tmp")
    with tmp_path.open("w", encoding="utf-8", newline="\n") as fh:
        fh.write(serialized)
    os.replace(tmp_path, target)
    return report_data


def _format_human_summary(result: dict[str, Any]) -> str:
    """生成可读的终端摘要输出。"""
    if not result.get("ok"):
        return f"[UNMEASURED] {result.get('reason', '未知原因')}"
    return (
        f"[MEASURED] verdict={result.get('verdict')} "
        f"measured_fps={result.get('measured_fps')} "
        f"effective_motion_fps={result.get('effective_motion_fps')} "
        f"dropped_ratio={result.get('dropped_frame_ratio')} "
        f"black_flash={result.get('black_flash_frames')} "
        f"white_flash={result.get('white_flash_frames')} "
        f"transitions={result.get('detected_transitions')}"
    )


def _build_arg_parser() -> argparse.ArgumentParser:
    """构建 CLI 参数解析器。"""
    parser = argparse.ArgumentParser(
        prog="playback_probe",
        description="yf-ppt 桌面 F5 真机放映帧率与黑闪/掉帧实测探针",
    )
    subparsers = parser.add_subparsers(dest="command", required=True)

    p_analyze = subparsers.add_parser("analyze", help="离线分析录屏视频")
    p_analyze.add_argument("video", help="录屏视频路径 (.mp4 等)")
    p_analyze.add_argument(
        "--expected-transitions",
        type=int,
        default=None,
        help="预期翻页过渡次数",
    )
    p_analyze.add_argument("--json", action="store_true", help="输出完整 JSON")

    p_live = subparsers.add_parser("live", help="Windows 真机启动 PowerPoint/WPS 放映录屏并分析")
    p_live.add_argument("pptx", help="PPTX 文件路径")
    p_live.add_argument("--out-dir", default=None, help="录屏输出目录")
    p_live.add_argument("--step-sec", type=float, default=1.6, help="每页停留秒数")
    p_live.add_argument("--fps", type=int, default=30, help="录屏帧率（5–120，>30 自动优先 ddagrab）")
    p_live.add_argument("--host", choices=HOST_CHOICES, default="auto", help="桌面放映宿主（auto|powerpoint|wps）")
    p_live.add_argument("--capture", choices=CAPTURE_CHOICES, default="auto", help="桌面录屏后端（auto|ddagrab|gdigrab）")
    p_live.add_argument("--max-slides", type=int, default=8, help="最大采样页数")
    p_live.add_argument("--keep-video", action="store_true", help="保留录屏 MP4 文件")
    p_live.add_argument(
        "--update-report",
        default=None,
        help="将遥测结果合并写入指定报告 JSON (playback_telemetry 字段)",
    )
    p_live.add_argument("--json", action="store_true", help="输出完整 JSON")
    return parser


def main(argv: list[str] | None = None) -> int:
    """命令行入口。"""
    parser = _build_arg_parser()
    args = parser.parse_args(argv)

    if args.command == "analyze":
        result = analyze_recording_video(
            args.video,
            expected_transitions=args.expected_transitions,
        )
    elif args.command == "live":
        result = probe_playback(
            args.pptx,
            out_dir=args.out_dir,
            step_interval_sec=args.step_sec,
            fps=args.fps,
            max_slides=args.max_slides,
            keep_video=args.keep_video,
            host=args.host,
            capture=args.capture,
        )
        if args.update_report:
            merge_telemetry_into_report(args.update_report, result)
    else:
        parser.error(f"未知子命令: {args.command}")
        return 2

    if args.json:
        print(json.dumps(result, ensure_ascii=False, indent=2))
    else:
        print(_format_human_summary(result))

    return 0 if result.get("ok") else 1


if __name__ == "__main__":
    raise SystemExit(main())
