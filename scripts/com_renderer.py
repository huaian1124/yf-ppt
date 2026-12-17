"""Windows 本机 PowerPoint / WPS COM 高保真无头导图后端（零 pywin32 依赖，自动安全回退 LibreOffice）。

安全与稳定性铁律：
1. 所有路径与参数严格通过环境变量传递至隔离 PowerShell 子进程，绝不向脚本拼接路径防命令注入；
2. 创建 COM 前快照既有 POWERPNT/wpp PID，仅关闭本次打开的 Presentation 句柄并恢复 DisplayAlerts/AutomationSecurity，
   超时仅终止本次新拉起的孤儿进程，绝不误杀用户已有窗口；
3. 自动按 ppt/presentation.xml 真实宽高比等比计算导出像素，防止 3:4 / 9:16 / 4:3 / 1:1 被强拉为 16:9；
4. auto 模式下依次尝试全部可用 COM 后端（powerpoint → wps），失败或非 Windows 优雅返回错误以回退 LibreOffice；
5. 明确标注仅验证静态导出帧，动态转场与放映帧率须在桌面实机目视确认。
"""
from __future__ import annotations

import csv
import io
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
from typing import Any
import xml.etree.ElementTree as ET
import zipfile

BACKEND_CHOICES: tuple[str, ...] = ("auto", "powerpoint", "wps", "libreoffice")
_PROGIDS: dict[str, tuple[str, str]] = {
    "powerpoint": ("PowerPoint.Application", "POWERPNT"),
    "wps": ("KWPP.Application", "wpp"),
}

# 纯静态 PowerShell COM 导出脚本（全部输入经环境变量读取，零字符串插值注入风险）
_PS_COM_EXPORT_SCRIPT = r"""
$ErrorActionPreference = 'Stop'
$pptxPath = $env:YF_COM_PPTX
$outDir   = $env:YF_COM_OUT
$progId   = $env:YF_COM_PROGID
$procName = $env:YF_COM_PROCNAME
$wPx      = [int]$env:YF_COM_WIDTH
$hPx      = [int]$env:YF_COM_HEIGHT
$incHidden = ($env:YF_COM_INCLUDE_HIDDEN -eq '1')

if (-not (Test-Path -LiteralPath $pptxPath)) { throw "PPTX not found" }
New-Item -ItemType Directory -Path $outDir -Force | Out-Null

$hadProc = @(Get-Process -Name $procName -ErrorAction SilentlyContinue).Count -gt 0
$app = $null
$pres = $null
$origAlerts = $null
$origSec = $null
try {
    $app = New-Object -ComObject $progId
    try {
        $origAlerts = $app.DisplayAlerts
        $app.DisplayAlerts = 1
    } catch {}
    try {
        $origSec = $app.AutomationSecurity
        # msoAutomationSecurityForceDisable = 3，阻止宏或外部链接弹窗阻塞自动化
        $app.AutomationSecurity = 3
    } catch {}
    # Open(FileName, ReadOnly=msoTrue(-1), Untitled=msoFalse(0), WithWindow=msoFalse(0))
    $pres = $app.Presentations.Open($pptxPath, -1, 0, 0)
    $idx = 0
    foreach ($slide in $pres.Slides) {
        $hidden = $false
        try {
            if ($slide.SlideShowTransition.Hidden -eq -1 -or $slide.SlideShowTransition.Hidden -eq $true) {
                $hidden = $true
            }
        } catch {}
        if ($hidden -and -not $incHidden) { continue }
        $idx += 1
        $dst = Join-Path $outDir ("pptx-s{0}.png" -f $idx)
        $slide.Export($dst, "PNG", $wPx, $hPx)
    }
    Write-Output ("OK:" + $idx)
} finally {
    if ($null -ne $pres) {
        try { $pres.Close() } catch {}
        try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($pres) } catch {}
    }
    if ($null -ne $app) {
        if ($hadProc) {
            if ($null -ne $origAlerts) { try { $app.DisplayAlerts = $origAlerts } catch {} }
            if ($null -ne $origSec) { try { $app.AutomationSecurity = $origSec } catch {} }
        } else {
            try { $app.Quit() } catch {}
        }
        try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($app) } catch {}
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
"""


def _probe_windows_progid(prog_id: str) -> bool:
    if sys.platform != "win32":
        return False
    try:
        import winreg

        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, prog_id):
            return True
    except OSError:
        return False


def detect_available_backends() -> dict[str, bool]:
    """只读探测本机可用 PPTX 静态导图后端（PowerPoint COM / WPS COM / LibreOffice）。"""
    pp = _probe_windows_progid("PowerPoint.Application")
    wps = _probe_windows_progid("KWPP.Application") or _probe_windows_progid("Kwpp.Application")
    soffice = bool(shutil.which("soffice"))
    if not soffice and sys.platform == "win32":
        for cand in (
            Path(r"C:\Program Files\LibreOffice\program\soffice.exe"),
            Path(r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"),
        ):
            if cand.is_file():
                soffice = True
                break
    return {"powerpoint": pp, "wps": wps, "libreoffice": soffice}


def _resolve_pptx_export_size(pptx_path: Path, width: int | None, height: int | None) -> tuple[int, int]:
    """按 ppt/presentation.xml 真实宽高比等比计算导出像素，保持与 verify_deck 一致。"""
    if width is not None and height is not None:
        return max(360, min(3840, int(width))), max(360, min(3840, int(height)))
    cx, cy = 12192000, 6858000
    try:
        with zipfile.ZipFile(pptx_path, "r") as zf:
            if "ppt/presentation.xml" in zf.namelist():
                raw = zf.read("ppt/presentation.xml")[:256 * 1024]
                if b"<!DOCTYPE" not in raw.upper() and b"<!ENTITY" not in raw.upper():
                    root = ET.fromstring(raw)
                    for elem in root.iter():
                        if elem.tag.endswith("}sldSz") or elem.tag == "sldSz":
                            c_x = int(elem.attrib.get("cx") or 0)
                            c_y = int(elem.attrib.get("cy") or 0)
                            if c_x > 0 and c_y > 0:
                                cx, cy = c_x, c_y
                            break
    except (OSError, ValueError, zipfile.BadZipFile, ET.ParseError):
        pass

    aspect = cx / max(1.0, float(cy))
    if width is not None:
        w = max(360, min(3840, int(width)))
        h = max(360, min(3840, int(round(w / max(0.1, aspect)))))
        return w, h
    if height is not None:
        h = max(360, min(3840, int(height)))
        w = max(360, min(3840, int(round(h * aspect))))
        return w, h

    if cx >= cy:
        # 横版/方版：严格贴合 1920x1080 外接框（16:9->1920x1080, 4:3->1440x1080, 1:1->1080x1080）
        scale = min(1920.0 / cx, 1080.0 / cy)
    else:
        # 竖版：贴合 1080x1920 外接框（3:4->1080x1440, 9:16->1080x1920）
        scale = min(1080.0 / cx, 1920.0 / cy)
    w = max(360, min(3840, int(round(cx * scale))))
    h = max(360, min(3840, int(round(cy * scale))))
    return w, h


def _list_pids_by_name(proc_name: str) -> set[int]:
    """通过 Windows 原生 tasklist 获取指定映像名的进程 PID 集合（零第三方依赖）。"""
    if sys.platform != "win32" or not proc_name:
        return set()
    img = proc_name if proc_name.lower().endswith(".exe") else f"{proc_name}.exe"
    try:
        res = subprocess.run(
            ["tasklist", "/FI", f"IMAGENAME eq {img}", "/FO", "CSV", "/NH"],
            capture_output=True,
            encoding="utf-8",
            errors="replace",
            timeout=5,
        )
    except (OSError, subprocess.SubprocessError):
        return set()
    pids: set[int] = set()
    for row in csv.reader(io.StringIO(res.stdout or "")):
        if len(row) >= 2 and row[0].strip().lower() == img.lower() and row[1].strip().isdigit():
            pids.add(int(row[1].strip()))
    return pids


def _kill_orphan_pids(proc_name: str, before_pids: set[int]) -> list[int]:
    """超时后仅强杀本次新增的孤儿 COM 宿主进程，绝不误杀用户原本打开的窗口。"""
    after = _list_pids_by_name(proc_name)
    orphans = sorted(after - before_pids)
    for pid in orphans:
        try:
            subprocess.run(
                ["taskkill", "/F", "/PID", str(pid)],
                capture_output=True,
                timeout=5,
            )
        except (OSError, subprocess.SubprocessError):
            pass
    return orphans


def _run_single_com_backend(
    chosen: str,
    src: Path,
    dest: Path,
    w_clamped: int,
    h_clamped: int,
    include_hidden: bool,
    timeout_clamped: int,
) -> dict[str, Any]:
    prog_id, proc_name = _PROGIDS[chosen]
    with tempfile.TemporaryDirectory(prefix="yf-com-") as tmp_str:
        tmp_dir = Path(tmp_str)
        ps_file = tmp_dir / "export_com.ps1"
        ps_file.write_text(_PS_COM_EXPORT_SCRIPT, encoding="utf-8-sig")
        staging = tmp_dir / "slides"
        staging.mkdir()

        env = os.environ.copy()
        env["YF_COM_PPTX"] = str(src)
        env["YF_COM_OUT"] = str(staging)
        env["YF_COM_PROGID"] = prog_id
        env["YF_COM_PROCNAME"] = proc_name
        env["YF_COM_WIDTH"] = str(w_clamped)
        env["YF_COM_HEIGHT"] = str(h_clamped)
        env["YF_COM_INCLUDE_HIDDEN"] = "1" if include_hidden else "0"

        before_pids = _list_pids_by_name(proc_name)
        try:
            proc = subprocess.run(
                ["powershell.exe", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", str(ps_file)],
                env=env,
                capture_output=True,
                encoding="utf-8",
                errors="replace",
                timeout=timeout_clamped,
            )
        except subprocess.TimeoutExpired:
            killed = _kill_orphan_pids(proc_name, before_pids)
            return {
                "ok": False,
                "renderer": f"{chosen}-com",
                "error": f"{chosen} COM 导出超时（>{timeout_clamped}s），已中止并清理新增进程 {killed}。",
                "images": [],
            }
        except OSError as exc:
            return {
                "ok": False,
                "renderer": f"{chosen}-com",
                "error": f"启动 PowerShell COM 进程失败：{exc}",
                "images": [],
            }

        if proc.returncode != 0:
            err_msg = (proc.stderr or proc.stdout or "").strip()[:400]
            return {
                "ok": False,
                "renderer": f"{chosen}-com",
                "error": f"rc={proc.returncode} {err_msg}",
                "images": [],
            }

        pngs = sorted(
            staging.glob("pptx-s*.png"),
            key=lambda p: int(re.search(r"(\d+)$", p.stem).group(1)) if re.search(r"(\d+)$", p.stem) else 0,
        )
        if not pngs:
            return {
                "ok": False,
                "renderer": f"{chosen}-com",
                "error": "COM 导出未生成任何 PNG 页面。",
                "images": [],
            }
        saved: list[str] = []
        for idx, src_png in enumerate(pngs, start=1):
            dst_png = dest / f"pptx-s{idx}.png"
            shutil.copy2(src_png, dst_png)
            saved.append(str(dst_png))

        return {
            "ok": True,
            "renderer": f"{chosen}-com",
            "images": saved,
            "size": [w_clamped, h_clamped],
            "playback_notice": "仅验证静态导出帧；动态 Morph/点击步进与放映帧率须在桌面 PowerPoint/WPS 实机目视确认。",
        }


def render_pptx_via_com(
    pptx_path: Path | str,
    out_dir: Path | str,
    *,
    backend: str = "auto",
    width: int | None = None,
    height: int | None = None,
    include_hidden: bool = False,
    timeout_sec: int = 90,
) -> dict[str, Any]:
    """通过 Windows 本机 PowerPoint 或 WPS COM 导出每页等比高清 PNG（pptx-s1.png ...）。"""
    if sys.platform != "win32":
        return {
            "ok": False,
            "renderer": "com-unavailable",
            "error": "COM 渲染仅支持 Windows 平台",
            "images": [],
        }
    req = str(backend or "auto").strip().lower()
    if req not in ("auto", "powerpoint", "wps"):
        return {
            "ok": False,
            "renderer": f"com-{req}",
            "error": f"不支持的 COM 后端：{backend!r}",
            "images": [],
        }
    src = Path(pptx_path).resolve()
    if not src.is_file():
        return {"ok": False, "renderer": f"{req}-com", "error": f"PPTX 文件不存在：{src}", "images": []}

    avail = detect_available_backends()
    order = ["powerpoint", "wps"] if req == "auto" else [req]
    candidates = [b for b in order if avail.get(b)]
    if not candidates:
        return {
            "ok": False,
            "renderer": f"{req}-com",
            "error": "本机未检测到可用的 PowerPoint 或 WPS COM 接口",
            "images": [],
        }

    dest = Path(out_dir).resolve()
    dest.mkdir(parents=True, exist_ok=True)
    for old in dest.glob("pptx-s*.png"):
        old.unlink()

    w_clamped, h_clamped = _resolve_pptx_export_size(src, width, height)
    timeout_clamped = max(10, min(300, int(timeout_sec)))

    errors: list[str] = []
    last_res: dict[str, Any] = {"ok": False, "renderer": f"{req}-com", "error": "", "images": []}
    for chosen in candidates:
        res = _run_single_com_backend(
            chosen, src, dest, w_clamped, h_clamped, include_hidden, timeout_clamped
        )
        if res.get("ok"):
            return res
        last_res = res
        errors.append(f"{chosen}: {res.get('error', '')}")
    if len(errors) > 1:
        last_res["error"] = " | ".join(errors)
    return last_res


def main(argv: list[str] | None = None) -> int:
    """独立命令行入口：通过本机 PowerPoint / WPS COM 批量导出等比高清单页 PNG。"""
    import argparse
    import json

    parser = argparse.ArgumentParser(description="通过 Windows 本机 PowerPoint / WPS COM 导出 PPTX 单页高清 PNG。")
    parser.add_argument("pptx", type=Path, help="源 PPTX 文件路径")
    parser.add_argument("--out-dir", type=Path, required=True, help="导出 PNG 目录")
    parser.add_argument("--backend", choices=("auto", "powerpoint", "wps"), default="auto", help="COM 后端（默认 auto）")
    parser.add_argument("--width", type=int, default=None, help="可选导出宽度（像素，高度自动等比推算）")
    parser.add_argument("--height", type=int, default=None, help="可选导出高度（像素）")
    parser.add_argument("--include-hidden", action="store_true", help="是否包含隐藏页")
    parser.add_argument("--timeout", type=int, default=90, help="导出超时秒数（默认 90）")
    parser.add_argument("--compact", action="store_true", help="输出单行紧凑 JSON 摘要")
    args = parser.parse_args(argv)

    res = render_pptx_via_com(
        args.pptx,
        args.out_dir,
        backend=args.backend,
        width=args.width,
        height=args.height,
        include_hidden=args.include_hidden,
        timeout_sec=args.timeout,
    )
    if args.compact:
        slim = {k: v for k, v in res.items() if k != "images"}
        slim["image_count"] = len(res.get("images") or [])
        print(json.dumps(slim, ensure_ascii=False, separators=(",", ":")))
    else:
        print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0 if res.get("ok") else 2


if __name__ == "__main__":
    raise SystemExit(main())
