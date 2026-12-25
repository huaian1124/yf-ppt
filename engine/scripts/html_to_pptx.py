#!/usr/bin/env python3
"""Universal DOM-to-PPTX Compiler (v2) for 1920x1080 multi-slide HTML decks.

Compiles ANY 1920x1080 HTML slide deck (`web/index.html`) into a 100% natively
editable 16:9 `.pptx` via Playwright DOM geometry + computed styles + python-pptx.

Key guarantees:
  - Layout-agnostic: zero hardcoded templates or fixed slide schemas.
  - True paint order: respects CSS z-index stacking contexts & DOM order.
  - Zero rasterized text: extracts exact rendered lines & inline runs via
    TreeWalker + Range.getClientRects() into native editable PowerPoint textboxes.
  - Accurate CJK & Latin font weight mapping (<a:latin> + <a:ea>).
  - Crisp single-side borders (hairlines, table rules, accent bars) as thin
    filled rectangles instead of 4-sided boxes.
  - Faithful gradients, cropped images, and inline <svg> via 2x DPR captures.
"""
from __future__ import annotations

import argparse
import base64
import functools
import hashlib
import http.server
import io
import json
import math
import os
import re
import shutil
import socketserver
import sys
import tempfile
import threading
import urllib.parse
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from lxml import etree
from PIL import Image, ImageOps
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE, MSO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.opc.package import Part
from pptx.opc.packuri import PackURI
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn
from pptx.util import Pt

CANVAS_W_PX = 1920.0
CANVAS_H_PX = 1080.0
EMU_PER_PX = 6350.0                     # 914_400 EMU/in / 144 px/in
PT_PER_PX = 0.5                         # 72 pt/in / 144 px/in (constant across all canvas ratios)
SLIDE_W_EMU = round(CANVAS_W_PX * EMU_PER_PX)  # 12_192_000 (13.333333 in)
SLIDE_H_EMU = round(CANVAS_H_PX * EMU_PER_PX)  # 6_858_000 (7.5 in)

_RATIO_CANVAS_PX: dict[str, tuple[int, int]] = {
    "16:9": (1920, 1080),
    "3:4": (1080, 1440),
    "9:16": (1080, 1920),
    "1:1": (1440, 1440),
    "1920x1080": (1920, 1080),
    "1080x1440": (1080, 1440),
    "1080x1920": (1080, 1920),
    "1440x1440": (1440, 1440),
}


def resolve_canvas_px(
    ratio: str | None = None,
    width: int | None = None,
    height: int | None = None,
) -> tuple[int, int] | None:
    if width is not None and height is not None and int(width) > 0 and int(height) > 0:
        return int(width), int(height)
    if ratio:
        tok = str(ratio).strip().lower().replace("×", "x").replace("/", ":")
        if tok in _RATIO_CANVAS_PX:
            return _RATIO_CANVAS_PX[tok]
        m = re.fullmatch(r"(\d+)\s*x\s*(\d+)", tok)
        if m and int(m.group(1)) > 0 and int(m.group(2)) > 0:
            return int(m.group(1)), int(m.group(2))
        raise ValueError(f"Unsupported canvas ratio/size: {ratio!r} (expected '16:9', '3:4', '9:16', '1:1', or 'WxH')")
    return None


def _detect_html_canvas_size(
    html_path: Path,
    width: int | None = None,
    height: int | None = None,
    ratio: str | None = None,
) -> tuple[int, int]:
    explicit = resolve_canvas_px(ratio=ratio, width=width, height=height)
    if explicit is not None:
        return explicit
    try:
        txt = html_path.read_text(encoding="utf-8", errors="ignore")
    except OSError:
        txt = ""
    if txt:
        m_data = re.search(r'\bdata-canvas\s*=\s*["\'](\d+)x(\d+)["\']', txt, re.I)
        if m_data:
            return int(m_data.group(1)), int(m_data.group(2))
        m_ratio = re.search(r'\bdata-ratio\s*=\s*["\']([^"\']+)["\']', txt, re.I)
        if m_ratio:
            try:
                by_ratio = resolve_canvas_px(ratio=m_ratio.group(1))
                if by_ratio is not None:
                    return by_ratio
            except ValueError:
                pass
        m_page = re.search(r"@page\s*\{\s*size\s*:\s*(\d+)px\s+(\d+)px", txt, re.I)
        if m_page:
            return int(m_page.group(1)), int(m_page.group(2))
        m_stage = re.search(
            r"\.(?:deck-stage|slide)\s*\{[^}]*?\bwidth\s*:\s*(\d+)px\s*;[^}]*?\bheight\s*:\s*(\d+)px",
            txt,
            re.I | re.S,
        )
        if m_stage:
            return int(m_stage.group(1)), int(m_stage.group(2))
    return int(round(CANVAS_W_PX)), int(round(CANVAS_H_PX))


def px_emu(value: float) -> int:
    return round(float(value) * EMU_PER_PX)


def px_pt(value: float) -> Pt:
    return Pt(max(1.0, float(value) * PT_PER_PX))


def _load_runtime_utils() -> Any | None:
    cand_res = (Path(__file__).resolve().parent / "_runtime_utils.py").resolve()
    for mod_name in ("_oil_slide_runtime_utils", "_runtime_utils"):
        mod = sys.modules.get(mod_name)
        mod_file = getattr(mod, "__file__", None) if mod is not None else None
        if mod_file:
            try:
                if Path(mod_file).resolve() == cand_res:
                    return mod
            except OSError:
                pass
    if not os.path.isfile(cand_res):
        return None
    try:
        import importlib.util

        spec = importlib.util.spec_from_file_location("_oil_slide_runtime_utils", cand_res)
        if spec is None or spec.loader is None:
            return None
        mod = importlib.util.module_from_spec(spec)
        sys.modules["_oil_slide_runtime_utils"] = mod
        spec.loader.exec_module(mod)
        return mod
    except Exception:
        return None


def _configure_utf8_stdio() -> None:
    ru = _load_runtime_utils()
    if ru is not None:
        ru.configure_utf8_stdio()
        return
    for stream in (sys.stdout, sys.stderr):
        if stream is not None:
            try:
                if not stream.isatty() and hasattr(stream, "reconfigure"):
                    stream.reconfigure(encoding="utf-8", errors="replace")
            except Exception:
                pass


def _launch_chromium(
    playwright_obj: Any,
    *,
    headless: bool = True,
    args: list[str] | None = None,
    executable_path: str | None = None,
    chromium_sandbox: bool | None = None,
    discover_system: bool = False,
) -> Any:
    ru = _load_runtime_utils()
    if ru is not None:
        return ru.launch_chromium(
            playwright_obj,
            headless=headless,
            args=args,
            executable_path=executable_path,
            chromium_sandbox=chromium_sandbox,
            discover_system=discover_system,
        )
    launch_kwargs: dict[str, Any] = {"headless": headless}
    if args is not None:
        launch_kwargs["args"] = list(args)
    if chromium_sandbox is not None:
        launch_kwargs["chromium_sandbox"] = chromium_sandbox
    if executable_path:
        launch_kwargs["executable_path"] = executable_path
    return playwright_obj.chromium.launch(**launch_kwargs)


def find_chrome_binary(explicit: str | None = None) -> str | None:
    ru = _load_runtime_utils()
    if ru is not None:
        return ru.find_chrome_binary(explicit)
    if explicit and Path(explicit).is_file():
        return explicit
    env_bin = os.environ.get("CHROME_BIN") or os.environ.get("CHROMIUM_BIN")
    if env_bin and Path(env_bin).is_file():
        return env_bin
    for cmd in ("google-chrome", "chromium", "chromium-browser", "chrome", "msedge"):
        found = shutil.which(cmd)
        if found:
            return found
    for path in (
        "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
        "/Applications/Chromium.app/Contents/MacOS/Chromium",
        "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",
        "/usr/bin/google-chrome",
        "/usr/bin/chromium",
        "/usr/bin/chromium-browser",
    ):
        if Path(path).is_file():
            return path
    return None


class _QuietHandler(http.server.SimpleHTTPRequestHandler):
    def do_GET(self) -> None:
        if self.path.split("?", 1)[0] == "/favicon.ico":
            self.send_response(204)
            self.end_headers()
            return
        super().do_GET()

    def log_message(self, format: str, *args: Any) -> None:
        pass


class _ThreadingStaticServer(socketserver.ThreadingTCPServer):
    allow_reuse_address = True
    daemon_threads = True
    request_queue_size = 64


def _start_static_server(root: Path) -> tuple[socketserver.TCPServer, int]:
    handler = functools.partial(_QuietHandler, directory=str(root))
    server = _ThreadingStaticServer(("127.0.0.1", 0), handler)
    port = int(server.server_address[1])
    # 缩短临时服务的退出等待，不改变网页加载或动画等待时间。
    thread = threading.Thread(target=server.serve_forever, kwargs={"poll_interval": 0.02}, daemon=True)
    thread.start()
    return server, port


def _infer_serve_root(html_path: Path) -> tuple[Path, str]:
    html_abs = html_path.resolve()
    parent = html_abs.parent
    grandparent = parent.parent
    if grandparent != parent and ((grandparent / "assets").is_dir() or parent.name == "web"):
        root = grandparent
    else:
        root = parent
    return root, html_abs.relative_to(root).as_posix()


# ---------------------------------------------------------------------------
# Color & python-pptx XML helpers
# ---------------------------------------------------------------------------

_ENGINE_SCRIPTS_DIR = str(Path(__file__).resolve().parent)
if _ENGINE_SCRIPTS_DIR not in sys.path:
    sys.path.insert(0, _ENGINE_SCRIPTS_DIR)
from _media_emit import (
    OPAQUE_JPEG_QUALITY,
    _CSS_GRAD_SIDE_ANGLES,
    _add_styled_line,
    _apply_native_linear_gradient,
    _attach_alpha,
    _clear_shape_shadow,
    _emit_native_linear_gradient_item,
    _ensure_pptx_safe_image,
    _parse_item_borders,
    _pil_has_real_alpha,
    _prepare_bg_cover_image,
    _save_optimal_pptx_image,
    _split_css_top_level_commas,
    add_native_shape,
    attach_svg_blip,
    parse_css_color,
    parse_css_linear_gradient,
    set_slide_picture_bg,
    set_slide_solid_bg,
)

from _font_map import (
    _EXPLICIT_CJK_FONTS,
    _EXPLICIT_MONO_FONTS,
    _EXPLICIT_SANS_FONTS,
    _EXPLICIT_SERIF_FONTS,
    _LOCAL_FONT_STEM_ALIASES,
    _MACOS_ONLY_CJK,
    _SCRIPTS_DIR,
    _coalesce_runs,
    _find_explicit_cjk_font,
    _get_display_tracking_fn,
    _has_local_font_hint,
    _installed_font_stems,
    _run_style_signature,
    _set_run_fonts,
    _set_run_letter_spacing_px,
    map_fonts,
)
_INSTALLED_FONT_CACHE: set[str] | None = None

def add_native_textbox(
    slide: Any,
    tb: dict[str, Any],
    *,
    canvas_w: float = CANVAS_W_PX,
    font_profile: str = "auto",
    wrap_mode: str = "reflow",
) -> Any:
    """Emit a native editable textbox from extracted visual lines & inline runs.

    In `wrap_mode="reflow"` (default), soft-wrapped visual lines carrying `joinFromPrev`
    ("space" or "direct") are merged back into logical reflowable paragraphs with
    `word_wrap = True`, while single-line / hard-broken boxes preserve `word_wrap = False`
    and legacy manifests without `joinFromPrev` behave identically to `exact`.
    """
    lines = tb.get("lines") or []
    if not lines:
        return None

    is_rtl = str(tb.get("direction") or "ltr").strip().lower() == "rtl"
    align_str = (tb.get("align") or "left").strip().lower()
    if align_str == "start":
        align_str = "right" if is_rtl else "left"
    elif align_str == "end":
        align_str = "left" if is_rtl else "right"
    if align_str == "center":
        pp_align = PP_ALIGN.CENTER
    elif align_str == "right":
        pp_align = PP_ALIGN.RIGHT
    else:
        pp_align = PP_ALIGN.LEFT

    max_fs = max(
        (float(r.get("fontSize", 24.0)) for ln in lines for r in (ln.get("runs") or [])),
        default=24.0,
    )
    has_heavy_run = any(
        int(r.get("fontWeight", 400)) >= 800
        for ln in lines
        for r in (ln.get("runs") or [])
    )
    has_tracked_or_condensed = any(
        float(r.get("letterSpacingPx", 0.0)) > 0.1
        or any(
            k in str(r.get("fontFamily", "")).lower()
            for k in ("bahnschrift", "barlow", "din", "oswald", "condensed")
        )
        for ln in lines
        for r in (ln.get("runs") or [])
    )

    line_lefts = [float(ln["x"]) for ln in lines]
    line_rights = [float(ln["x"]) + float(ln["w"]) for ln in lines]
    line_tops = [float(ln["y"]) for ln in lines]
    line_bottoms = [float(ln["y"]) + float(ln["h"]) for ln in lines]

    min_x = min(line_lefts)
    max_x = max(line_rights)
    raw_w = max(1.0, max_x - min_x)

    # Defensively parse optional blockWidth (ignore non-numeric / bool / huge-int / non-positive values)
    raw_bw = tb.get("blockWidth")
    block_w = 0.0
    if isinstance(raw_bw, (int, float)) and not isinstance(raw_bw, bool):
        try:
            bw_val = float(raw_bw)
        except (TypeError, ValueError, OverflowError):
            bw_val = 0.0
        if math.isfinite(bw_val) and bw_val > 0.0:
            block_w = bw_val

    # Group visual lines into logical paragraphs when reflow mode is enabled and metadata exists
    use_reflow = (
        str(wrap_mode or "reflow").strip().lower() == "reflow"
        and any("joinFromPrev" in ln for ln in lines)
    )
    paragraphs_data: list[dict[str, Any]] = []
    if use_reflow:
        for l_idx, ln in enumerate(lines):
            if l_idx > 0:
                raw_join = ln.get("joinFromPrev")
                join_mode = raw_join.strip().lower() if isinstance(raw_join, str) else "hard"
                if join_mode not in ("hard", "space", "direct"):
                    join_mode = "hard"
            else:
                join_mode = "hard"
            line_runs = [dict(r) for r in (ln.get("runs") or []) if r.get("text")]
            if l_idx == 0 or join_mode == "hard" or not paragraphs_data:
                paragraphs_data.append({"runs": line_runs, "line_indices": [l_idx]})
            else:
                cur_para = paragraphs_data[-1]
                if join_mode == "space" and cur_para["runs"]:
                    last_txt = str(cur_para["runs"][-1].get("text") or "")
                    if not last_txt.endswith(" "):
                        cur_para["runs"][-1]["text"] = last_txt + " "
                cur_para["runs"].extend(line_runs)
                cur_para["line_indices"].append(l_idx)
        for p_obj in paragraphs_data:
            p_obj["runs"] = _coalesce_runs(p_obj["runs"])
        has_soft_wrapped_para = any(len(p_obj["line_indices"]) >= 2 for p_obj in paragraphs_data)
        # Mixed narrow soft-wrap + overflowing nowrap line: if any line overflows block_w,
        # widening the entire box to raw_w would unwrap narrow soft-wrapped lines -> fall back to exact mode.
        if has_soft_wrapped_para and block_w > 0.0 and raw_w > block_w + 2.0:
            paragraphs_data = [
                {
                    "runs": [dict(r) for r in (ln.get("runs") or []) if r.get("text")],
                    "line_indices": [l_idx],
                }
                for l_idx, ln in enumerate(lines)
            ]
            has_soft_wrapped_para = False
    else:
        for l_idx, ln in enumerate(lines):
            paragraphs_data.append(
                {
                    "runs": [dict(r) for r in (ln.get("runs") or []) if r.get("text")],
                    "line_indices": [l_idx],
                }
            )
        has_soft_wrapped_para = False

    # Safe width padding so Keynote/PowerPoint/LibreOffice font metric differences
    # (especially wider 'Arial Black' advance widths or condensed/tracked Latin fonts) NEVER clip trailing glyphs.
    pad_w = max(14.0, max_fs * 0.28)
    if has_heavy_run:
        pad_w = max(pad_w, raw_w * 0.12 + max_fs * 0.28)
    if has_tracked_or_condensed and not has_soft_wrapped_para:
        pad_w = max(pad_w, raw_w * 0.22 + max_fs * 0.65)

    if has_soft_wrapped_para:
        if block_w > 0.0:
            # Keep box_w tight to block_w (plus minimal metric safety margin) so narrow wrap columns stay intact
            safety = max(4.0, max_fs * 0.12)
            reflow_w = max(raw_w + safety, block_w + safety)
            if has_heavy_run:
                reflow_w = max(reflow_w, block_w + max(6.0, max_fs * 0.16), raw_w + max(6.0, max_fs * 0.16))
        else:
            reflow_w = raw_w + max(8.0, max_fs * 0.22)
            if has_heavy_run:
                reflow_w = max(reflow_w, raw_w + pad_w)
        if pp_align == PP_ALIGN.CENTER:
            center_x = sum((l + r) * 0.5 for l, r in zip(line_lefts, line_rights)) / len(lines)
            box_w = reflow_w
            box_x = center_x - box_w * 0.5
        elif pp_align == PP_ALIGN.RIGHT:
            box_w = reflow_w
            box_x = max_x - box_w
        else:
            box_x = min_x
            box_w = reflow_w
    else:
        if pp_align == PP_ALIGN.CENTER:
            center_x = sum((l + r) * 0.5 for l, r in zip(line_lefts, line_rights)) / len(lines)
            box_w = raw_w + pad_w * 2.0
            box_x = center_x - box_w * 0.5
        elif pp_align == PP_ALIGN.RIGHT:
            box_w = raw_w + pad_w
            box_x = max_x - box_w
        else:
            box_x = min_x
            box_w = raw_w + pad_w

    if has_heavy_run or has_soft_wrapped_para or (has_tracked_or_condensed and not has_soft_wrapped_para):
        max_canvas_w = max(1.0, float(canvas_w))
        # Only clamp padding expansion against [min(0, min_x), max(canvas_w, max_x)]
        # so intentionally off-slide text preserves its exact center-x / anchor.
        min_bound = min(0.0, min_x)
        max_bound = max(max_canvas_w, max_x)
        avail_w = max(1.0, max_bound - min_bound)
        if pp_align == PP_ALIGN.RIGHT:
            anchor_right = min(max_x, max_bound)
            if box_x < min_bound:
                box_x = min_bound
                box_w = max(1.0, anchor_right - min_bound)
            elif box_x + box_w > max_bound:
                box_w = min(box_w, avail_w)
                box_x = max(min_bound, max_bound - box_w)
        elif pp_align == PP_ALIGN.CENTER:
            # Preserve exact center_x whenever the visual lines are intentionally off-slide
            if min_x >= 0.0 and max_x <= max_canvas_w and (box_x < min_bound or box_x + box_w > max_bound):
                if min_bound < center_x < max_bound:
                    half_w = min(box_w * 0.5, center_x - min_bound, max_bound - center_x)
                    if half_w * 2.0 >= raw_w:
                        box_w = max(1.0, half_w * 2.0)
                        box_x = center_x - half_w
                    else:
                        box_w = min(box_w, avail_w)
                        box_x = max(min_bound, min(center_x - box_w * 0.5, max_bound - box_w))
                else:
                    box_w = min(box_w, avail_w)
                    box_x = max(min_bound, min(box_x, max_bound - box_w))
        else:
            if box_x < min_bound:
                box_x = min_bound
            if box_x + box_w > max_bound:
                box_w = max(1.0, max_bound - box_x)

    # Vertical geometry: use exact visual top & height
    min_y = min(line_tops)
    max_y = max(line_bottoms)
    box_h = max(max_y - min_y + max(6.0, max_fs * 0.15), max_fs * 1.15)

    # Compute per-paragraph internal line spacing strictly from consecutive soft-joined lines
    # within each paragraph (never polluted by hard-break gaps between paragraphs), and compute
    # explicit space_before across hard breaks when extra vertical gap exists.
    para_line_steps: list[float] = []
    for p_idx, p_obj in enumerate(paragraphs_data):
        l_indices = p_obj["line_indices"]
        internal_steps: list[float] = []
        for k in range(len(l_indices) - 1):
            st = float(lines[l_indices[k + 1]]["y"]) - float(lines[l_indices[k]]["y"])
            if st > 1.0:
                internal_steps.append(st)
        if internal_steps:
            para_line_steps.append(sum(internal_steps) / len(internal_steps))
        else:
            ln0 = lines[l_indices[0]]
            p_fs = max((float(r.get("fontSize", 24.0)) for r in p_obj["runs"]), default=max_fs)
            default_step = max(float(ln0["h"]), p_fs * 1.15)
            # Measure compact line-to-line step for legacy manifests (no joinFromPrev) AND for
            # unmerged soft-wrapped lines (exact mode or mixed-width nowrap fallback), while keeping
            # explicit hard breaks separate so extra vertical gaps become space_before on the next paragraph.
            used_measured_step = False
            if p_idx + 1 < len(paragraphs_data):
                next_l0 = paragraphs_data[p_idx + 1]["line_indices"][0]
                next_join = lines[next_l0].get("joinFromPrev")
                next_join_norm = next_join.strip().lower() if isinstance(next_join, str) else None
                if next_join is None or next_join_norm in ("space", "direct"):
                    delta = float(lines[next_l0]["y"]) - float(ln0["y"])
                    if 1.0 < delta <= default_step * 1.45:
                        default_step = delta
                        used_measured_step = True
            if not used_measured_step and p_idx > 0:
                cur_join = ln0.get("joinFromPrev")
                cur_join_norm = cur_join.strip().lower() if isinstance(cur_join, str) else None
                if cur_join is None or cur_join_norm in ("space", "direct"):
                    prev_l_last = paragraphs_data[p_idx - 1]["line_indices"][-1]
                    delta_prev = float(ln0["y"]) - float(lines[prev_l_last]["y"])
                    if 1.0 < delta_prev <= default_step * 1.45:
                        default_step = delta_prev
            para_line_steps.append(default_step)

    para_space_before_px: list[float] = [0.0] * len(paragraphs_data)
    for p_idx in range(1, len(paragraphs_data)):
        prev_last_l = paragraphs_data[p_idx - 1]["line_indices"][-1]
        next_first_l = paragraphs_data[p_idx]["line_indices"][0]
        prev_step = para_line_steps[p_idx - 1]
        expected_next_y = float(lines[prev_last_l]["y"]) + prev_step
        extra_gap = float(lines[next_first_l]["y"]) - expected_next_y
        if extra_gap > 2.0:
            para_space_before_px[p_idx] = extra_gap

    # Calibrate Keynote first-line vertical baseline against Chromium Range.getClientRects():
    # - Single-line large display glyphs use Keynote default leading and sit slightly low -> lift ~4%.
    # - Multi-line blocks with tight fixed line_spacing (step < line0_h) lose top half-leading on line 0
    #   in Keynote and shift upward -> compensate downward proportionally to (line0_h - step0).
    y_nudge = 0.0
    if max_fs >= 64.0:
        y_nudge = -max_fs * 0.04
    if len(lines) > 1 and para_line_steps:
        line0_h = float(lines[0]["h"])
        step0 = para_line_steps[0]
        if line0_h > step0:
            y_nudge += min(max_fs * 0.22, (line0_h - step0) * 0.45)

    box = slide.shapes.add_textbox(
        px_emu(box_x),
        px_emu(min_y + y_nudge),
        max(1, px_emu(box_w)),
        max(1, px_emu(box_h)),
    )
    tf = box.text_frame
    tf.clear()
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.word_wrap = bool(has_soft_wrapped_para)
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = MSO_ANCHOR.TOP

    for p_idx, p_obj in enumerate(paragraphs_data):
        p = tf.paragraphs[0] if p_idx == 0 else tf.add_paragraph()
        p.alignment = pp_align
        if is_rtl:
            p._p.get_or_add_pPr().set("rtl", "1")
        sb_px = para_space_before_px[p_idx]
        p.space_before = Pt(round(sb_px * PT_PER_PX, 2)) if sb_px > 2.0 else Pt(0)
        p.space_after = Pt(0)
        if len(lines) > 1:
            step_px = para_line_steps[p_idx]
            p.line_spacing = Pt(max(4.0, step_px * PT_PER_PX))

        for run_data in p_obj["runs"]:
            txt = run_data.get("text", "")
            if not txt:
                continue
            run = p.add_run()
            run.text = txt
            fs_px = float(run_data.get("fontSize", 24.0))
            fw = int(run_data.get("fontWeight", 400))
            latin, ea, is_bold = map_fonts(run_data.get("fontFamily", ""), fw, font_profile=font_profile)
            run.font.name = latin
            _set_run_fonts(run, latin, ea, font_size_px=fs_px)
            run.font.size = px_pt(fs_px)
            run.font.bold = is_bold
            run.font.italic = str(run_data.get("fontStyle", "normal")).lower() in ("italic", "oblique")

            parsed = parse_css_color(run_data.get("color"))
            eff_alpha = float(run_data.get("opacity", 1.0))
            if parsed:
                rgb, col_a = parsed
                run.font.color.rgb = rgb
                final_a = col_a * eff_alpha
                if final_a < 0.999:
                    _attach_alpha(run._r.get_or_add_rPr(), final_a)

            ls_px = float(run_data.get("letterSpacingPx", 0.0))
            if abs(ls_px) >= 0.05:
                _set_run_letter_spacing_px(run, ls_px)
            elif fs_px >= 64.0:
                # >=32pt(64px) 与 >=48pt(96px) 大标题未显式设 CSS 字距时，施加克制光学负字距
                track_fn = _get_display_tracking_fn()
                if track_fn is not None:
                    opt_spc = track_fn(fs_px * PT_PER_PX, txt)
                    if opt_spc != 0:
                        run._r.get_or_add_rPr().set("spc", str(opt_spc))

            href_raw = str(run_data.get("href") or "").strip()
            if (
                href_raw
                and href_raw.lower().startswith(("https://", "http://", "mailto:"))
                and not re.search(r"[\x00-\x1f\x7f\s]", href_raw)
            ):
                run.hyperlink.address = href_raw

    return box


# ---------------------------------------------------------------------------
# Browser DOM Extraction Script & Versioned Slide Manifest
# ---------------------------------------------------------------------------
#
# Slide Manifest Schema (manifest_version = 1):
# {
#   "manifest_version": 1,
#   "canvas": { "width": 1920, "height": 1080 },
#   "slides": [
#     {
#       "slideIdx": 1,
#       "backgroundColor": "rgb(255, 255, 255)",
#       "hasBackgroundImage": false,
#       "backgroundImageCss": "",
#       "motionPreset": "none",
#       "transition": "auto",
#       "transitionDur": null,
#       "hasVisibleText": true,
#       "items": [ ... ],           # paint-ordered DOM items from extract_slide_dom.js
#       "captureRequests": [        # descriptors for elements/backgrounds needing raster capture
#         { "captureId": "h2p-1-1", "kind": "svg", "slideIdx": 1, "rect": {...}, "hideChildren": false }
#       ]
#     }
#   ]
# }

from _slide_motion_emit import (
    _MOTION_DEFAULTS,
    _NS_MC,
    _NS_P,
    _NS_P14,
    _NS_P159,
    _apply_slide_timing,
    _apply_slide_transition,
    _build_entrance_effect_xml,
    _insert_slide_motion_node,
)
from _manifest_audit import (
    MANIFEST_VERSION,
    _VALID_MANIFEST_ITEM_KINDS,
    _ManifestAssetResolver,
    _extract_single_bg_url,
    _image_has_transparency,
    _is_finite_num,
    _is_within_root,
    _normalize_asset_key_variants,
    _resolve_local_img_path,
    audit_compiled_pptx,
    audit_pptx_timing_xml,
    extract_slide_capture_requests,
    get_unfulfilled_capture_requests,
    validate_slide_manifest,
)


def resolve_extract_slide_dom_js_path() -> Path:
    here = Path(__file__).resolve().parent
    candidates: list[Path] = [here / "extract_slide_dom.js"]
    for env_key in ("OIL_SLIDE_DIR", "OIL_ART_PPT_DIR"):
        env_val = (os.environ.get(env_key) or "").strip()
        if env_val:
            candidates.append(Path(env_val).resolve() / "scripts" / "extract_slide_dom.js")
    candidates.extend(
        [
            here.parent / "oil-slide" / "scripts" / "extract_slide_dom.js",
            here.parent.parent / "oil-slide" / "oil-slide" / "scripts" / "extract_slide_dom.js",
        ]
    )
    for cand in candidates:
        if cand.is_file():
            return cand.resolve()
    raise FileNotFoundError(
        f"Cannot locate extract_slide_dom.js (searched: {[str(c) for c in candidates]})"
    )


_EXTRACT_SLIDE_DOM_JS_PATH_CACHE: Path | None = None
_EXTRACT_SLIDE_DOM_JS_CACHE: str | None = None


def _get_extract_slide_dom_js_path() -> Path:
    global _EXTRACT_SLIDE_DOM_JS_PATH_CACHE
    if _EXTRACT_SLIDE_DOM_JS_PATH_CACHE is None:
        _EXTRACT_SLIDE_DOM_JS_PATH_CACHE = resolve_extract_slide_dom_js_path()
    return _EXTRACT_SLIDE_DOM_JS_PATH_CACHE


def _get_extract_slide_dom_js() -> str:
    global _EXTRACT_SLIDE_DOM_JS_CACHE
    if _EXTRACT_SLIDE_DOM_JS_CACHE is None:
        _EXTRACT_SLIDE_DOM_JS_CACHE = _get_extract_slide_dom_js_path().read_text(encoding="utf-8")
    return _EXTRACT_SLIDE_DOM_JS_CACHE


def __getattr__(name: str) -> Any:
    if name == "EXTRACT_SLIDE_DOM_JS":
        return _get_extract_slide_dom_js()
    if name == "EXTRACT_SLIDE_DOM_JS_PATH":
        return _get_extract_slide_dom_js_path()
    raise AttributeError(f"module {__name__!r} has no attribute {name!r}")


from _box_table_emit import (
    _emit_box_item,
    _emit_table_item,
    _set_cell_border_xml,
)

def _capture_element_png(
    page: Any,
    slide_idx: int,
    capture_id: str,
    out_png: Path,
    hide_children: bool = False,
    *,
    clip_rect: dict[str, Any] | None = None,
    canvas_w: float = CANVAS_W_PX,
    canvas_h: float = CANVAS_H_PX,
) -> bool:
    sel = f'[data-h2p-id="{capture_id}"]'
    loc = page.locator(sel).first
    if loc.count() == 0:
        return False
    # Isolate ONLY the target element (hide active slide + all siblings so overlapping z-layers never bleed into capture)
    sl_rect = page.evaluate(
        """([idx, sel, hideChildren]) => {
            const sl = document.querySelector(`.slide[data-slide="${idx}"]`) ||
                       document.querySelector(`[data-slide="${idx}"]`) ||
                       document.querySelector('.slide.is-active, .slide.active') ||
                       document.body;
            const el = document.querySelector(sel);
            if (!el) return null;
            window.__h2pIso = {
                sl,
                slVisVal: sl.style.getPropertyValue('visibility'),
                slVisPrio: sl.style.getPropertyPriority('visibility'),
                bodyBg: document.body.style.background,
                htmlBg: document.documentElement.style.background,
                el,
                elVisVal: el.style.getPropertyValue('visibility'),
                elVisPrio: el.style.getPropertyPriority('visibility'),
                elColor: el.style.color,
                hiddenNodes: [],
            };
            const keepVisible = new Set([el]);
            if (!hideChildren) {
                for (const desc of Array.from(el.querySelectorAll('*'))) {
                    keepVisible.add(desc);
                }
            }
            const ancestors = new Set();
            for (let anc = el.parentElement; anc && anc !== sl; anc = anc.parentElement) {
                ancestors.add(anc);
            }
            const isoStyle = document.createElement('style');
            isoStyle.id = '__h2p-iso-style';
            isoStyle.textContent = '[data-h2p-iso-hide="1"],[data-h2p-iso-hide="1"]::before,[data-h2p-iso-hide="1"]::after{visibility:hidden!important;}';
            (document.head || document.documentElement).appendChild(isoStyle);
            window.__h2pIso.isoStyle = isoStyle;
            document.documentElement.style.background = 'transparent';
            document.body.style.background = 'transparent';
            sl.setAttribute('data-h2p-iso-hide', '1');
            sl.style.setProperty('visibility', 'hidden', 'important');
            for (const node of Array.from(sl.querySelectorAll('*'))) {
                if (keepVisible.has(node)) continue;
                const isAnc = ancestors.has(node);
                window.__h2pIso.hiddenNodes.push([
                    node,
                    node.style.getPropertyValue('visibility'),
                    node.style.getPropertyPriority('visibility'),
                    isAnc ? null : node.style.getPropertyValue('opacity'),
                    isAnc ? null : node.style.getPropertyPriority('opacity'),
                ]);
                node.setAttribute('data-h2p-iso-hide', '1');
                node.style.setProperty('visibility', 'hidden', 'important');
                if (!isAnc) {
                    node.style.setProperty('opacity', '0', 'important');
                }
            }
            el.style.setProperty('visibility', 'visible', 'important');
            if (hideChildren) {
                el.style.color = 'transparent';
            }
            const r = sl.getBoundingClientRect();
            return { x: r.left, y: r.top, w: r.width, h: r.height };
        }""",
        [slide_idx, sel, hide_children],
    )
    try:
        if clip_rect is not None and isinstance(sl_rect, dict):
            cw_f = max(1.0, float(canvas_w))
            ch_f = max(1.0, float(canvas_h))
            cx = max(0.0, float(clip_rect["x"]))
            cy = max(0.0, float(clip_rect["y"]))
            cw = min(cw_f, float(clip_rect["x"]) + float(clip_rect["w"])) - cx
            ch = min(ch_f, float(clip_rect["y"]) + float(clip_rect["h"])) - cy
            if cw <= 0.5 or ch <= 0.5:
                return False
            vp_scale_x = (float(sl_rect["w"]) / cw_f) if float(sl_rect.get("w") or 0) > 0 else 1.0
            vp_scale_y = (float(sl_rect["h"]) / ch_f) if float(sl_rect.get("h") or 0) > 0 else 1.0
            vp_clip = {
                "x": max(0.0, float(sl_rect["x"]) + cx * vp_scale_x),
                "y": max(0.0, float(sl_rect["y"]) + cy * vp_scale_y),
                "width": max(1.0, cw * vp_scale_x),
                "height": max(1.0, ch * vp_scale_y),
            }
            page.screenshot(path=str(out_png), clip=vp_clip, omit_background=True, animations="disabled", timeout=15000)
        else:
            loc.screenshot(path=str(out_png), omit_background=True, animations="disabled", timeout=15000)
        ok = out_png.is_file() and out_png.stat().st_size > 0
    except Exception:
        ok = False
    finally:
        page.evaluate(
            """() => {
                const st = window.__h2pIso;
                if (!st) return;
                for (const [node, prevVisVal, prevVisPrio, prevOpVal, prevOpPrio] of st.hiddenNodes) {
                    node.removeAttribute('data-h2p-iso-hide');
                    if (prevVisVal) {
                        node.style.setProperty('visibility', prevVisVal, prevVisPrio || '');
                    } else {
                        node.style.removeProperty('visibility');
                    }
                    if (prevOpVal !== null) {
                        if (prevOpVal) {
                            node.style.setProperty('opacity', prevOpVal, prevOpPrio || '');
                        } else {
                            node.style.removeProperty('opacity');
                        }
                    }
                }
                st.sl.removeAttribute('data-h2p-iso-hide');
                if (st.isoStyle && st.isoStyle.parentNode) {
                    st.isoStyle.parentNode.removeChild(st.isoStyle);
                }
                st.el.style.color = st.elColor || '';
                if (st.elVisVal) {
                    st.el.style.setProperty('visibility', st.elVisVal, st.elVisPrio || '');
                } else {
                    st.el.style.removeProperty('visibility');
                }
                if (st.slVisVal) {
                    st.sl.style.setProperty('visibility', st.slVisVal, st.slVisPrio || '');
                } else {
                    st.sl.style.removeProperty('visibility');
                }
                document.body.style.background = st.bodyBg || '';
                document.documentElement.style.background = st.htmlBg || '';
                delete window.__h2pIso;
            }"""
        )
    return ok


def _capture_slide_bg_with_bottom_img(page: Any, slide_idx: int, capture_id: str, out_png: Path) -> bool:
    """Capture 1920x1080 composite of the slide background plus one full-bleed bottom <img>, hiding all other content."""
    sel = f'[data-h2p-id="{capture_id}"]'
    page.evaluate(
        """([idx, sel]) => {
            const sl = document.querySelector(`.slide[data-slide="${idx}"]`) ||
                       document.querySelector(`[data-slide="${idx}"]`) ||
                       document.querySelector('.slide.is-active, .slide.active');
            const target = document.querySelector(sel);
            if (!sl || !target) return;
            const keep = new Set();
            let cur = target;
            while (cur && cur !== sl) {
                keep.add(cur);
                cur = cur.parentElement;
            }
            window.__h2pBgImgHidden = [];
            for (const el of Array.from(sl.querySelectorAll('*'))) {
                if (keep.has(el)) continue;
                window.__h2pBgImgHidden.push([el, el.style.visibility]);
                el.style.visibility = 'hidden';
            }
        }""",
        [slide_idx, sel],
    )
    try:
        page.screenshot(path=str(out_png), full_page=False, animations="disabled", timeout=15000)
        ok = out_png.is_file() and out_png.stat().st_size > 0
    except Exception:
        ok = False
    finally:
        page.evaluate(
            """() => {
                for (const [el, prev] of (window.__h2pBgImgHidden || [])) {
                    el.style.visibility = prev;
                }
                delete window.__h2pBgImgHidden;
            }"""
        )
    return ok


def _add_picture_fit(
    slide: Any,
    img_path: Path,
    x: float,
    y: float,
    w: float,
    h: float,
    tmp_dir: Path | None = None,
    alt: str | None = None,
    *,
    trim_opaque_padding: bool = False,
    preserve_full_res: bool = False,
) -> Any:
    if not img_path.is_file() or w <= 0.2 or h <= 0.2:
        return None
    eff_path = img_path
    eff_x, eff_y, eff_w, eff_h = float(x), float(y), float(w), float(h)
    if trim_opaque_padding and tmp_dir is not None:
        try:
            with Image.open(img_path) as raw:
                if "A" in raw.getbands() or raw.mode in ("RGBA", "LA", "PA"):
                    rgba = raw.convert("RGBA")
                    iw, ih = rgba.size
                    bbox = rgba.getchannel("A").getbbox()
                    if bbox and bbox != (0, 0, iw, ih):
                        x0, y0, x1, y1 = bbox
                        # 1.5x DPR 截图外缘常带 1–2px 半透明抗锯齿边，检查内缩 2px 核心是否全不透明
                        if (x1 - x0) > 16 and (y1 - y0) > 16:
                            inner_bbox = (x0 + 2, y0 + 2, x1 - 2, y1 - 2)
                            lo, _ = rgba.crop(inner_bbox).getchannel("A").getextrema()
                            if lo >= 252:
                                cropped = rgba.crop(inner_bbox)
                                x0, y0, x1, y1 = inner_bbox
                                eff_x = x + w * (x0 / max(1, iw))
                                eff_y = y + h * (y0 / max(1, ih))
                                eff_w = w * ((x1 - x0) / max(1, iw))
                                eff_h = h * ((y1 - y0) / max(1, ih))
                                tkey = hashlib.sha1(f"trim:{img_path}:{inner_bbox}".encode("utf-8")).hexdigest()[:16]
                                tmp_dir.mkdir(parents=True, exist_ok=True)
                                tpath = tmp_dir / f"trim-{tkey}.jpg"
                                if not tpath.is_file():
                                    cropped.convert("RGB").save(
                                        tpath, format="JPEG", quality=OPAQUE_JPEG_QUALITY, optimize=True, progressive=True
                                    )
                                eff_path = tpath
        except Exception:
            pass
    # 非全幅小槽图自动按 1.5x 上限安全收敛像素；全幅底图与镜窗变焦图（data-yf-lens）保持原分辨率共享 Blob
    max_px = None if (preserve_full_res or (eff_w >= 1760 and eff_h >= 980)) else (max(240, round(eff_w * 1.5)), max(240, round(eff_h * 1.5)))
    safe_path = _ensure_pptx_safe_image(eff_path, tmp_dir, max_px=max_px)
    photo = slide.shapes.add_picture(
        str(safe_path), px_emu(eff_x), px_emu(eff_y), width=max(1, px_emu(eff_w)), height=max(1, px_emu(eff_h))
    )
    if alt is not None:
        photo._element.nvPicPr.cNvPr.set("descr", alt)
    return photo


def _apply_optional_crop_mask(pic: Any, item: dict[str, Any]) -> None:
    if pic is None:
        return
    lens = item.get("lensCrop")
    if isinstance(lens, (list, tuple)) and len(lens) == 4:
        try:
            cl, ct, cr, cb = (max(0.0, min(0.95, float(v))) for v in lens)
            if cl + cr < 0.98 and ct + cb < 0.98:
                pic.crop_left = cl
                pic.crop_top = ct
                pic.crop_right = cr
                pic.crop_bottom = cb
        except (TypeError, ValueError):
            pass
    mask = str(item.get("cropMask") or "").strip().lower()
    if not mask:
        return
    if str(_SCRIPTS_DIR) not in sys.path:
        sys.path.insert(0, str(_SCRIPTS_DIR))
    try:
        from visual_framing import apply_native_image_crop_shape

        apply_native_image_crop_shape(pic, mask)
    except (ImportError, ValueError) as exc:
        print(f"[html_to_pptx] 忽略无效图片矢量裁切 {mask!r}：{exc}", file=sys.stderr)


def _emit_direct_picture_with_borders(
    slide: Any,
    img_path: Path,
    item: dict[str, Any],
    x: float,
    y: float,
    w: float,
    h: float,
    tmp_dir: Path | None = None,
) -> Any:
    """Embed a direct local picture and preserve any visible CSS borders natively in PPTX."""
    keep_full = bool(item.get("lensCrop"))
    parsed_edges, uniform = _parse_item_borders(item)
    if uniform:
        bw, b_rgb, b_alpha, b_style = parsed_edges["top"]
        # Center stroke on the CSS border-box perimeter
        inset = min(bw * 0.5, min(w, h) * 0.25)
        pic = _add_picture_fit(
            slide,
            img_path,
            x + inset,
            y + inset,
            max(0.5, w - 2.0 * inset),
            max(0.5, h - 2.0 * inset),
            tmp_dir=tmp_dir,
            alt=item.get("alt"),
            preserve_full_res=keep_full,
        )
        if pic is not None:
            pic.line.color.rgb = b_rgb
            pic.line.width = Pt(max(0.35, bw * PT_PER_PX))
            if b_style == "dashed":
                pic.line.dash_style = MSO_LINE_DASH_STYLE.DASH
            elif b_style == "dotted":
                pic.line.dash_style = MSO_LINE_DASH_STYLE.ROUND_DOT
            ln = pic._element.spPr.find(qn("a:ln"))
            if ln is not None:
                _attach_alpha(ln, b_alpha)
            _clear_shape_shadow(pic)
        return pic

    bt = parsed_edges["top"][0] if "top" in parsed_edges else 0.0
    br = parsed_edges["right"][0] if "right" in parsed_edges else 0.0
    bb = parsed_edges["bottom"][0] if "bottom" in parsed_edges else 0.0
    bl = parsed_edges["left"][0] if "left" in parsed_edges else 0.0
    pic = _add_picture_fit(
        slide,
        img_path,
        x + bl,
        y + bt,
        max(0.5, w - bl - br),
        max(0.5, h - bt - bb),
        tmp_dir=tmp_dir,
        alt=item.get("alt"),
        preserve_full_res=keep_full,
    )
    if pic is not None and parsed_edges:
        for side, (bw_f, b_rgb, b_alpha, b_style) in parsed_edges.items():
            if b_style in ("dashed", "dotted"):
                if side == "top":
                    _add_styled_line(slide, x, y + bw_f / 2.0, x + w, y + bw_f / 2.0, b_rgb, b_alpha, bw_f, b_style)
                elif side == "bottom":
                    _add_styled_line(slide, x, y + h - bw_f / 2.0, x + w, y + h - bw_f / 2.0, b_rgb, b_alpha, bw_f, b_style)
                elif side == "left":
                    _add_styled_line(slide, x + bw_f / 2.0, y, x + bw_f / 2.0, y + h, b_rgb, b_alpha, bw_f, b_style)
                elif side == "right":
                    _add_styled_line(slide, x + w - bw_f / 2.0, y, x + w - bw_f / 2.0, y + h, b_rgb, b_alpha, bw_f, b_style)
                continue
            if side == "top":
                add_native_shape(slide, x, y, w, bw_f, fill_rgba=(b_rgb, b_alpha))
            elif side == "bottom":
                add_native_shape(slide, x, y + h - bw_f, w, bw_f, fill_rgba=(b_rgb, b_alpha))
            elif side == "left":
                add_native_shape(slide, x, y, bw_f, h, fill_rgba=(b_rgb, b_alpha))
            elif side == "right":
                add_native_shape(slide, x + w - bw_f, y, bw_f, h, fill_rgba=(b_rgb, b_alpha))
    return pic


def _motion_duration(prs, slide, base):
    """生成时当前页刚加入末尾，回看上一个可放映的画面。"""
    if __package__:
        from .morph_geometry import change, duration
    else:
        from morph_geometry import change, duration

    index = len(prs.slides) - 2
    while index >= 0 and prs.slides[index]._element.get("show") in ("0", "false"):
        index -= 1
    if index < 0:
        return base
    before = {s.name: s for s in prs.slides[index].shapes if s.name.startswith("!!")}
    timings = []
    for item in slide.shapes:
        prior = before.get(item.name)
        if prior is None or prior.shape_type != item.shape_type or item.has_chart:
            continue
        if any(s._element.xpath("./*/p:cNvPr[@hidden='1' or @hidden='true']") for s in (item, prior)):
            continue
        _, _, reach, scale, turn, crop = change(prior, item, prs.slide_width, prs.slide_height)
        if reach or crop or turn:
            timings.append(duration(reach, scale, turn, crop, base))
    return max(timings, default=base)


def _build_slide_from_extracted(
    prs: Any,
    blank_layout: Any,
    s_idx: int,
    extracted: dict[str, Any],
    *,
    canvas_w: int,
    canvas_h: int,
    tmp_dir: Path,
    resolver: _ManifestAssetResolver,
    prev_morph_ids: set[str],
    page: Any = None,
    font_profile: str = "auto",
    wrap_mode: str = "reflow",
    using_template: bool = False,
    morph_chapter: int = 0,
) -> tuple[dict[str, Any], set[str]]:
    slide = prs.slides.add_slide(blank_layout)
    if using_template:
        # 清理官方多母版新建页自带的空正文/标题占位框（保留 dt/ftr/sldNum 页眉页脚与全部母版静态 LOGO/底纹）
        for ph_sh in list(slide.placeholders):
            ph_el = ph_sh._element.find(f".//{qn('p:nvPr')}/{qn('p:ph')}")
            ph_type = str(ph_el.get("type") or "body") if ph_el is not None else "body"
            if ph_type not in ("dt", "ftr", "sldNum"):
                parent = ph_sh._element.getparent()
                if parent is not None:
                    parent.remove(ph_sh._element)

    # 1. Slide background (solid fallback or locked native OOXML <p:bg><p:bgPr><a:blipFill>)
    # 模板直注模式下若页面未声明不透明背景，则保留母版背景继承，避免纯黑/纯白覆写官方母版。
    bg_parsed = parse_css_color(extracted.get("backgroundColor"))
    has_opaque_bg = bool(bg_parsed and bg_parsed[1] > 0.01)
    explicit_bg = extracted.get("hasExplicitBg")
    if using_template:
        if has_opaque_bg and (explicit_bg is not False):
            set_slide_solid_bg(slide, bg_parsed[0])
    elif has_opaque_bg:
        set_slide_solid_bg(slide, bg_parsed[0])
    else:
        set_slide_solid_bg(slide, RGBColor(255, 255, 255))

    has_picture_bg = False
    if extracted.get("hasBackgroundImage"):
        single_url = _extract_single_bg_url(extracted.get("backgroundImageCss"))
        local_bg_p = resolver.resolve(single_url) if single_url else None
        if local_bg_p is not None:
            set_slide_picture_bg(
                slide,
                _prepare_bg_cover_image(local_bg_p, tmp_dir, canvas_w, canvas_h),
                tmp_dir,
            )
            has_picture_bg = True
        else:
            bg_png = resolver.resolve_capture(f"s{s_idx}-bg")
            if bg_png is None and page is not None:
                cand_bg = tmp_dir / f"s{s_idx}-bg.png"
                page.evaluate(
                    """(idx) => {
                        const sl = document.querySelector(`.slide[data-slide="${idx}"]`) ||
                                   document.querySelector(`[data-slide="${idx}"]`) ||
                                   document.querySelector('.slide.is-active, .slide.active');
                        if (!sl) return;
                        sl.__h2pBgHidden = [];
                        for (const ch of Array.from(sl.children)) {
                            sl.__h2pBgHidden.push([ch, ch.style.visibility]);
                            ch.style.visibility = 'hidden';
                        }
                    }""",
                    s_idx,
                )
                try:
                    page.screenshot(path=str(cand_bg), full_page=False, animations="disabled", timeout=15000)
                finally:
                    page.evaluate(
                        """(idx) => {
                            const sl = document.querySelector(`.slide[data-slide="${idx}"]`) ||
                                       document.querySelector(`[data-slide="${idx}"]`) ||
                                       document.querySelector('.slide.is-active, .slide.active');
                            if (!sl) return;
                            for (const [ch, prev] of (sl.__h2pBgHidden || [])) {
                                ch.style.visibility = prev;
                            }
                            delete sl.__h2pBgHidden;
                        }""",
                        s_idx,
                    )
                if cand_bg.is_file():
                    bg_png = cand_bg
            if bg_png is not None and bg_png.is_file():
                set_slide_picture_bg(slide, bg_png, tmp_dir)
                has_picture_bg = True

    # 2. Emit all paint-ordered items and track native OOXML motion metadata
    counts = {
        "box": 0,
        "table": 0,
        "gradient_box": 0,
        "native_gradient": 0,
        "transformed": 0,
        "img": 0,
        "svg": 0,
        "svg_vector": 0,
        "text": 0,
        "picture_bg": 1 if has_picture_bg else 0,
    }
    fg_emitted = 0
    motion_preset = str(extracted.get("motionPreset") or "refined").strip().lower()
    if motion_preset not in _MOTION_DEFAULTS:
        motion_preset = "refined"
    preset_cfg = _MOTION_DEFAULTS[motion_preset]

    curr_morph_ids: set[str] = set()
    used_morph_names: set[str] = set()
    morph_kind_counts: dict[tuple[str, str], int] = {}
    raw_anim_entries: list[dict[str, Any]] = []
    click_step_shapes: dict[int, list[int]] = {}
    anim_seq = 0

    def _register_item_motion(item_obj: dict[str, Any], created_shapes: list[Any]) -> None:
        nonlocal anim_seq
        if not created_shapes:
            return
        m = item_obj.get("motion")
        if not isinstance(m, dict):
            return
        mid = str(m.get("morphId") or "").strip()
        item_kind = str(item_obj.get("kind") or "shape")
        if mid:
            ch_prefix = f"f{morph_chapter}-" if morph_chapter > 0 else ""
            scoped_mid = f"{ch_prefix}{mid}"
            curr_morph_ids.add(scoped_mid)
            for sh_idx, sh in enumerate(created_shapes):
                primary_name = f"!!{scoped_mid}"
                if m.get("counter") and sh.has_text_frame:
                    prop = sh._element.xpath("./*/p:cNvPr")[0]
                    prop.set("descr", (prop.get("descr", "") + " yf-counter=1").strip())
                if sh_idx == 0 and primary_name not in used_morph_names:
                    chosen_name = primary_name
                else:
                    ck = (scoped_mid, item_kind)
                    morph_kind_counts[ck] = morph_kind_counts.get(ck, 0) + 1
                    chosen_name = f"!!{scoped_mid}__{item_kind}_{morph_kind_counts[ck]}"
                used_morph_names.add(chosen_name)
                try:
                    sh.name = chosen_name
                except Exception:
                    pass

        pptx_rot = m.get("pptxRot")
        pptx_shadow = str(m.get("pptxShadow") or "").strip().lower()
        pptx_fill = str(m.get("pptxFill") or "").strip().lower()
        if pptx_rot is not None:
            try:
                rot_val = float(pptx_rot) % 360.0
                for sh in created_shapes:
                    sh.rotation = rot_val
            except Exception:
                pass
        if pptx_fill == "slide-bg":
            for sh in created_shapes:
                try:
                    el = sh._element
                    if el.tag.endswith("}sp"):
                        el.set("useBgFill", "1")
                        sp_pr = el.find(qn("p:spPr"))
                        if sp_pr is not None:
                            for ft in ("a:noFill", "a:solidFill", "a:gradFill", "a:blipFill", "a:pattFill"):
                                old_f = sp_pr.find(qn(ft))
                                if old_f is not None:
                                    sp_pr.remove(old_f)
                except Exception:
                    pass
        if pptx_shadow in ("deep-slot", "lens-soft", "text-subtle"):
            shdw_map = {
                "deep-slot": '<a:effectLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:outerShdw blurRad="177800" dist="0" algn="ctr"><a:srgbClr val="071324"><a:alpha val="46000"/></a:srgbClr></a:outerShdw></a:effectLst>',
                "lens-soft": '<a:effectLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:outerShdw blurRad="127000" dist="50800" dir="10800000" algn="ctr"><a:srgbClr val="071324"><a:alpha val="32000"/></a:srgbClr></a:outerShdw></a:effectLst>',
                "text-subtle": '<a:effectLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:outerShdw blurRad="76200" dist="19050" dir="5400000"><a:srgbClr val="071324"><a:alpha val="30000"/></a:srgbClr></a:outerShdw></a:effectLst>',
            }
            for sh in created_shapes:
                try:
                    sp_pr = sh._element.find(qn("p:spPr"))
                    if sp_pr is not None:
                        old_eff = sp_pr.find(qn("a:effectLst"))
                        if old_eff is not None:
                            sp_pr.remove(old_eff)
                        sp_pr.append(parse_xml(shdw_map[pptx_shadow]))
                except Exception:
                    pass

        anim_kind = str(m.get("anim") or "").strip().lower()
        raw_cs = m.get("clickStep")
        has_click_step = (
            motion_preset != "none"
            and anim_kind != "none"
            and not m.get("isHeader")
            and isinstance(raw_cs, int)
            and not isinstance(raw_cs, bool)
            and raw_cs >= 1
        )
        if has_click_step:
            bucket = click_step_shapes.setdefault(raw_cs, [])
            for sh in created_shapes:
                sid = getattr(sh, "shape_id", None)
                if isinstance(sid, int) and sid > 0 and sid not in bucket:
                    bucket.append(sid)
        elif anim_kind and anim_kind != "none" and not m.get("isHeader"):
            for sh in created_shapes:
                anim_seq += 1
                raw_anim_entries.append(
                    {
                        "spid": int(sh.shape_id),
                        "anim": anim_kind,
                        "order": int(m.get("animOrder") or 1),
                        "delay_ms": m.get("animDelay"),
                        "dur_ms": m.get("animDur"),
                        "offset": m.get("animOffset"),
                        "trigger": str(m.get("animTrigger") or "auto"),
                        "morph_id": mid,
                        "seq": anim_seq,
                    }
                )

    for item in extracted.get("items") or []:
        kind = item.get("kind")
        before_n = len(slide.shapes)
        if kind == "box":
            _emit_box_item(slide, item)
            counts["box"] += 1
            fg_emitted += 1
        elif kind == "table":
            if _emit_table_item(slide, item, font_profile=font_profile) is not None:
                counts["table"] += 1
                fg_emitted += 1
        elif kind == "transformed_visual":
            r = item["rect"]
            cid = str(item.get("captureId") or "")
            out_png = resolver.resolve_capture(cid)
            if out_png is None and page is not None and cid:
                cand_png = tmp_dir / f"{cid}.png"
                if _capture_element_png(
                    page,
                    s_idx,
                    cid,
                    cand_png,
                    hide_children=bool(item.get("hideChildren")),
                    clip_rect=r if item.get("captureClip") else None,
                    canvas_w=canvas_w,
                    canvas_h=canvas_h,
                ):
                    out_png = cand_png
            if out_png is not None and out_png.is_file():
                cx = max(0.0, float(r["x"]))
                cy = max(0.0, float(r["y"]))
                cw = min(float(canvas_w), float(r["x"]) + float(r["w"])) - cx
                ch = min(float(canvas_h), float(r["y"]) + float(r["h"])) - cy
                if cw > 0.5 and ch > 0.5:
                    _add_picture_fit(slide, out_png, cx, cy, cw, ch, tmp_dir=tmp_dir)
                    counts["transformed"] += 1
                    fg_emitted += 1
        elif kind == "gradient_box":
            native_grad_shape = _emit_native_linear_gradient_item(slide, item)
            if native_grad_shape is not None:
                counts["gradient_box"] += 1
                counts["native_gradient"] += 1
                fg_emitted += 1
            else:
                r = item["rect"]
                cid = str(item.get("captureId") or "")
                out_png = resolver.resolve_capture(cid)
                if out_png is None and page is not None and cid:
                    cand_png = tmp_dir / f"{cid}.png"
                    if _capture_element_png(page, s_idx, cid, cand_png, hide_children=bool(item.get("hasChildren"))):
                        out_png = cand_png
                if out_png is not None and out_png.is_file():
                    cx = max(0.0, float(r["x"]))
                    cy = max(0.0, float(r["y"]))
                    cw = min(float(canvas_w), float(r["x"]) + float(r["w"])) - cx
                    ch = min(float(canvas_h), float(r["y"]) + float(r["h"])) - cy
                    _add_picture_fit(slide, out_png, cx, cy, cw, ch, tmp_dir=tmp_dir)
                    counts["gradient_box"] += 1
                    fg_emitted += 1
        elif kind == "svg":
            r = item["rect"]
            cid = str(item.get("captureId") or "")
            out_png = resolver.resolve_capture(cid)
            if out_png is None and page is not None and cid:
                cand_png = tmp_dir / f"{cid}.png"
                if _capture_element_png(page, s_idx, cid, cand_png, hide_children=False):
                    out_png = cand_png
            if out_png is not None and out_png.is_file():
                svg_pic = _add_picture_fit(
                    slide,
                    out_png,
                    float(r["x"]),
                    float(r["y"]),
                    float(r["w"]),
                    float(r["h"]),
                    tmp_dir=tmp_dir,
                )
                if svg_pic is not None and item.get("svgMarkup"):
                    if attach_svg_blip(slide, svg_pic, item.get("svgMarkup")):
                        counts["svg_vector"] += 1
                counts["svg"] += 1
                fg_emitted += 1
        elif kind == "img":
            r = item["rect"]
            x, y, w, h = float(r["x"]), float(r["y"]), float(r["w"]), float(r["h"])
            is_full_bleed_bottom = (
                fg_emitted == 0
                and x <= 2.0
                and y <= 2.0
                and w >= canvas_w - 4.0
                and h >= canvas_h - 4.0
                and not (item.get("motion") or {}).get("morphId")
            )
            if is_full_bleed_bottom:
                img_opacity = float(item.get("opacity", 1.0))
                local_p = resolver.resolve(item.get("src", "")) if not item.get("needsCapture") else None
                can_direct_bg = (
                    local_p is not None
                    and img_opacity >= 0.99
                    and (not has_picture_bg or not _image_has_transparency(local_p))
                )
                if can_direct_bg and local_p is not None:
                    set_slide_picture_bg(
                        slide,
                        _prepare_bg_cover_image(local_p, tmp_dir, canvas_w, canvas_h),
                        tmp_dir,
                    )
                    if not has_picture_bg:
                        counts["picture_bg"] += 1
                    has_picture_bg = True
                    continue
                cid = str(item.get("captureId") or "")
                if cid:
                    out_png = resolver.resolve_capture(f"{cid}-bg") or resolver.resolve_capture(cid)
                    if out_png is None and page is not None:
                        cand_png = tmp_dir / f"{cid}-bg.png"
                        captured = (
                            _capture_slide_bg_with_bottom_img(page, s_idx, cid, cand_png)
                            if has_picture_bg
                            else _capture_element_png(page, s_idx, cid, cand_png, hide_children=False)
                        )
                        if captured:
                            out_png = cand_png
                    if out_png is not None and out_png.is_file():
                        set_slide_picture_bg(slide, out_png, tmp_dir)
                        if not has_picture_bg:
                            counts["picture_bg"] += 1
                        has_picture_bg = True
                        continue

            if not item.get("needsCapture"):
                local_p = resolver.resolve(item.get("src", ""))
                if local_p is not None:
                    pic_obj = _emit_direct_picture_with_borders(slide, local_p, item, x, y, w, h, tmp_dir=tmp_dir)
                    _apply_optional_crop_mask(pic_obj, item)
                    counts["img"] += 1
                    fg_emitted += 1
                    _register_item_motion(item, list(slide.shapes)[before_n:])
                    continue
            cid = str(item.get("captureId") or "")
            if cid:
                out_png = resolver.resolve_capture(cid)
                if out_png is None and page is not None:
                    cand_png = tmp_dir / f"{cid}.png"
                    if _capture_element_png(page, s_idx, cid, cand_png, hide_children=False):
                        out_png = cand_png
                if out_png is not None and out_png.is_file():
                    cx = max(0.0, x)
                    cy = max(0.0, y)
                    cw = min(float(canvas_w), x + w) - cx
                    ch = min(float(canvas_h), y + h) - cy
                    if cw > 1 and ch > 1:
                        pic_obj = _add_picture_fit(slide, out_png, cx, cy, cw, ch, tmp_dir=tmp_dir, alt=item.get("alt"), trim_opaque_padding=True)
                        _apply_optional_crop_mask(pic_obj, item)
                        counts["img"] += 1
                        fg_emitted += 1
        elif kind == "text":
            add_native_textbox(
                slide,
                item,
                canvas_w=float(canvas_w),
                font_profile=font_profile,
                wrap_mode=wrap_mode,
            )
            counts["text"] += 1
            fg_emitted += 1

        created_now = list(slide.shapes)[before_n:]
        _register_item_motion(item, created_now)

    # 3. Apply native OOXML slide transition (including p159:morph) & entrance <p:timing>
    matched_morph_ids = curr_morph_ids & prev_morph_ids
    raw_trans = str(extracted.get("transition") or "auto").strip().lower()
    custom_dur = extracted.get("transitionDur")
    applied_transition = "none"
    if motion_preset != "none" and raw_trans != "none":
        if s_idx == 1:
            if raw_trans in ("fade", "push", "push-up", "wipe", "zoom", "blinds", "blinds-vert", "blinds-horz"):
                t_dur = int(custom_dur) if custom_dur is not None else preset_cfg.get(raw_trans, preset_cfg["fade"])
                applied_transition = _apply_slide_transition(slide, raw_trans, t_dur)
        else:
            if raw_trans in ("morph", "morph-char", "morph-word") or (raw_trans == "auto" and bool(matched_morph_ids)):
                if matched_morph_ids or raw_trans in ("morph", "morph-char", "morph-word"):
                    eff_kind = raw_trans if raw_trans in ("morph", "morph-char", "morph-word") else "morph"
                    base_dur = preset_cfg.get(eff_kind, preset_cfg["morph"])
                    t_dur = int(custom_dur) if custom_dur is not None else (
                        base_dur if eff_kind in ("morph-char", "morph-word") else _motion_duration(prs, slide, base_dur)
                    )
                    applied_transition = _apply_slide_transition(slide, eff_kind, t_dur)
            elif raw_trans in ("prism", "push", "push-up", "wipe", "zoom", "blinds", "blinds-vert", "blinds-horz"):
                t_dur = int(custom_dur) if custom_dur is not None else preset_cfg.get(raw_trans, preset_cfg["push"])
                applied_transition = _apply_slide_transition(slide, raw_trans, t_dur)
            else:
                # 桌面 PowerPoint 原生 <p:fade> 会首帧坠黑，通过零共享锚点 GPU <p159:morph> 实现 0 黑闪纯光学交叉淡化
                t_dur = int(custom_dur) if custom_dur is not None else preset_cfg["fade"]
                applied_transition = _apply_slide_transition(slide, "crossfade", t_dur)

    effective_anim_entries = [
        e
        for e in raw_anim_entries
        if not (applied_transition in ("morph", "morph-char", "morph-word") and e.get("morph_id") and e["morph_id"] in matched_morph_ids)
    ]
    animated_count = (
        _apply_slide_timing(slide, effective_anim_entries, preset_cfg)
        if motion_preset != "none"
        else 0
    )
    click_step_count = 0
    if motion_preset != "none" and click_step_shapes:
        if str(_SCRIPTS_DIR) not in sys.path:
            sys.path.insert(0, str(_SCRIPTS_DIR))
        try:
            from motion_kit.ooxml import append_click_step_effects

            click_step_count = append_click_step_effects(slide, list(click_step_shapes.items()))
        except (ImportError, ValueError) as exc:
            print(f"[html_to_pptx] 点击步进时序写入降级：{exc}", file=sys.stderr)

    dropped_images = extracted.get("droppedImages") or []
    stats = {
        "slide": s_idx,
        "emitted": counts,
        "dropped_images": dropped_images,
        "transition": applied_transition,
        "morph_matched": sorted(matched_morph_ids),
        "animated_shapes": animated_count + click_step_count,
        "click_step_shapes": click_step_count,
        "slots": extracted.get("slots") or {},
    }
    return stats, curr_morph_ids


_EP_NS = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"
_GENERIC_TITLES = {"", "presentation", "document", "slide deck", "untitled", "index"}


def _is_valid_xml10_char(ch: str) -> bool:
    cp = ord(ch)
    return (
        cp in (0x9, 0xA, 0xD)
        or (0x20 <= cp <= 0xD7FF)
        or (0xE000 <= cp <= 0xFFFD)
        or (0x10000 <= cp <= 0x10FFFF)
    )


def _strip_xml_control_chars(text: str) -> str:
    return "".join(ch for ch in text if _is_valid_xml10_char(ch))


def _resolve_deck_title(prs: Any, explicit_title: str | None = None, fallback_stem: str = "") -> str:
    """Resolve a clean presentation title from HTML <title>, slide 1 largest text, or filename stem."""
    cleaned = re.sub(r"\s+", " ", _strip_xml_control_chars(str(explicit_title or ""))).strip()
    if cleaned and cleaned.lower() not in _GENERIC_TITLES:
        return cleaned[:120]
    if len(prs.slides) > 0:
        best_pt = -1.0
        best_text = ""
        for shape in prs.slides[0].shapes:
            if not shape.has_text_frame:
                continue
            txt = re.sub(r"\s+", " ", _strip_xml_control_chars(shape.text_frame.text or "")).strip()
            if not txt:
                continue
            max_pt = 0.0
            for para in shape.text_frame.paragraphs:
                if para.font and para.font.size:
                    max_pt = max(max_pt, float(para.font.size.pt))
                for run in para.runs:
                    if run.font and run.font.size:
                        max_pt = max(max_pt, float(run.font.size.pt))
            if max_pt > best_pt:
                best_pt = max_pt
                best_text = txt
        if best_text:
            return best_text[:120]
    stem = re.sub(r"[-_]+", " ", _strip_xml_control_chars(str(fallback_stem or ""))).strip()
    return (stem or "Presentation")[:120]


def _sanitize_pptx_doc_props(
    prs: Any,
    *,
    title: str | None = None,
    canvas_w: int = int(CANVAS_W_PX),
    canvas_h: int = int(CANVAS_H_PX),
    fallback_stem: str = "",
) -> None:
    """Replace stock python-pptx docProps/core.xml and docProps/app.xml defaults with clean, accurate metadata."""
    resolved_title = _resolve_deck_title(prs, explicit_title=title, fallback_stem=fallback_stem)
    now_utc = datetime.now(timezone.utc)

    cp = prs.core_properties
    cp.title = resolved_title
    cp.author = "Oil Slide"
    cp.last_modified_by = "Oil Slide"
    cp.comments = ""
    cp.created = now_utc
    cp.modified = now_utc
    cp.revision = 1

    total_slides = len(prs.slides)
    total_paragraphs = 0
    total_words = 0
    for slide in prs.slides:
        for shape in slide.shapes:
            tfs: list[Any] = []
            if shape.has_table:
                for row in shape.table.rows:
                    for cell in row.cells:
                        tfs.append(cell.text_frame)
            elif shape.has_text_frame:
                tfs.append(shape.text_frame)
            for tf in tfs:
                for para in tf.paragraphs:
                    txt = (para.text or "").strip()
                    if txt:
                        total_paragraphs += 1
                        total_words += len(re.findall(r"[A-Za-z0-9_]+|[\u3400-\u9fff]", txt))

    ratio = float(canvas_w) / max(1.0, float(canvas_h))
    pres_fmt = "On-screen Show (16:9)" if abs(ratio - (16.0 / 9.0)) < 0.02 else "Custom"

    for part in prs.part.package.iter_parts():
        if str(getattr(part, "partname", "")).lower() != "/docprops/app.xml":
            continue
        try:
            root = etree.fromstring(part.blob)
            updates = {
                "Application": "Oil Slide",
                "PresentationFormat": pres_fmt,
                "Slides": str(total_slides),
                "Paragraphs": str(total_paragraphs),
                "Words": str(total_words),
                "TotalTime": "0",
            }
            for tag, val in updates.items():
                el = root.find(f"{{{_EP_NS}}}{tag}")
                if el is None:
                    el = etree.SubElement(root, f"{{{_EP_NS}}}{tag}")
                el.text = val
            for stale_tag in ("HeadingPairs", "TitlesOfParts"):
                stale_el = root.find(f"{{{_EP_NS}}}{stale_tag}")
                if stale_el is not None:
                    root.remove(stale_el)
            part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
        except Exception:
            pass
        break


def _init_presentation_canvas(
    *,
    canvas_w: int,
    canvas_h: int,
    template_path: Path | str | None = None,
    template_layout: str | None = None,
    deck_palette: dict[str, Any] | None = None,
    font_profile: str = "auto",
    override_size: bool = False,
) -> tuple[Any, Any, int, int, int, int, dict[str, Any] | None]:
    """初始化新建或官方模板 Presentation，并在新稿上写入规范 OOXML theme1.xml。"""
    if str(_SCRIPTS_DIR) not in sys.path:
        sys.path.insert(0, str(_SCRIPTS_DIR))
    template_info: dict[str, Any] | None = None
    if template_path is not None:
        from ooxml_theme import open_template_presentation

        prs, blank_layout, template_info = open_template_presentation(
            template_path, layout_hint=template_layout, drop_existing_slides=True
        )
        if override_size:
            slide_w_emu = round(canvas_w * EMU_PER_PX)
            slide_h_emu = round(canvas_h * EMU_PER_PX)
            prs.slide_width = slide_w_emu
            prs.slide_height = slide_h_emu
        else:
            slide_w_emu = int(prs.slide_width)
            slide_h_emu = int(prs.slide_height)
            canvas_w = round(slide_w_emu / EMU_PER_PX)
            canvas_h = round(slide_h_emu / EMU_PER_PX)
        return prs, blank_layout, canvas_w, canvas_h, slide_w_emu, slide_h_emu, template_info

    slide_w_emu = round(canvas_w * EMU_PER_PX)
    slide_h_emu = round(canvas_h * EMU_PER_PX)
    prs = Presentation()
    prs.slide_width = slide_w_emu
    prs.slide_height = slide_h_emu
    sld_sz = getattr(prs._element, "sldSz", None)
    if sld_sz is not None:
        sld_sz.set("type", "screen16x9" if (canvas_w == 1920 and canvas_h == 1080) else "custom")
    blank_layout = prs.slide_layouts[6]
    if isinstance(deck_palette, dict) and deck_palette:
        try:
            from ooxml_theme import apply_ooxml_theme

            latin_f, ea_f, _ = map_fonts("", 400, font_profile=font_profile)
            apply_ooxml_theme(prs, deck_palette, latin_font=latin_f, ea_font=ea_f)
        except (ImportError, OSError, ValueError) as exc:
            print(f"[html_to_pptx] 主题写入降级：{exc}", file=sys.stderr)
    return prs, blank_layout, canvas_w, canvas_h, slide_w_emu, slide_h_emu, template_info


def build_pptx_from_manifest(
    manifest: dict[str, Any],
    assets: Any,
    out_path: Path | str,
    *,
    do_audit: bool = True,
    allowed_root: Path | None = None,
    serve_root: Path | None = None,
    port: int | None = None,
    font_profile: str = "auto",
    wrap_mode: str = "reflow",
    template_path: Path | str | None = None,
    template_layout: str | None = None,
    slide_layout_hints: dict[int, str] | None = None,
    slide_roles: dict[int, str] | None = None,
    deck_palette: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Build a native editable PPTX directly from a versioned slide manifest with zero Playwright/Chromium."""
    validate_slide_manifest(manifest)

    out_abs = Path(out_path).resolve()
    out_abs.parent.mkdir(parents=True, exist_ok=True)

    canvas = manifest["canvas"]
    canvas_w = int(round(float(canvas["width"])))
    canvas_h = int(round(float(canvas["height"])))
    prs, blank_layout, canvas_w, canvas_h, slide_w_emu, slide_h_emu, template_info = _init_presentation_canvas(
        canvas_w=canvas_w,
        canvas_h=canvas_h,
        template_path=template_path,
        template_layout=template_layout,
        deck_palette=deck_palette,
        font_profile=font_profile,
        override_size=False,
    )

    per_slide_stats: list[dict[str, Any]] = []
    prev_morph_ids: set[str] = set()
    morph_chapter = 0

    with tempfile.TemporaryDirectory(prefix="manifest2pptx-") as tmp_str:
        tmp_dir = Path(tmp_str)
        resolver = _ManifestAssetResolver(
            assets,
            tmp_dir,
            serve_root=serve_root,
            port=port,
            allowed_root=allowed_root,
        )
        total_slides = len(manifest["slides"])
        for idx, slide_data in enumerate(manifest["slides"], start=1):
            s_idx = int(slide_data.get("slideIdx") or idx)
            page_layout = blank_layout
            if template_path is not None and template_info is not None:
                from ooxml_theme import resolve_slide_layout

                page_layout = resolve_slide_layout(
                    prs,
                    template_info,
                    page=s_idx,
                    total=total_slides,
                    slide_layout_hint=(slide_layout_hints or {}).get(s_idx),
                    slide_role=(slide_roles or {}).get(s_idx),
                    default_layout=blank_layout,
                    explicit_global_layout=bool(template_layout),
                )
            if s_idx > 1 and str(slide_data.get("transition") or "auto").strip().lower() in ("fade", "crossfade", "dissolve"):
                morph_chapter += 1
            stats, prev_morph_ids = _build_slide_from_extracted(
                prs,
                page_layout,
                s_idx,
                slide_data,
                canvas_w=canvas_w,
                canvas_h=canvas_h,
                tmp_dir=tmp_dir,
                resolver=resolver,
                prev_morph_ids=prev_morph_ids,
                page=None,
                font_profile=font_profile,
                wrap_mode=wrap_mode,
                using_template=template_path is not None,
                morph_chapter=morph_chapter,
            )
            per_slide_stats.append(stats)

    _sanitize_pptx_doc_props(
        prs,
        title=str(manifest.get("title") or "").strip() or None,
        canvas_w=canvas_w,
        canvas_h=canvas_h,
        fallback_stem=out_abs.stem,
    )
    prs.save(str(out_abs))
    result: dict[str, Any] = {
        "ok": True,
        "out": str(out_abs),
        "bytes": out_abs.stat().st_size,
        "canvas": {"width": canvas_w, "height": canvas_h},
        "slide_count": len(per_slide_stats),
        "compiled_slides": per_slide_stats,
    }
    if do_audit:
        audit = audit_compiled_pptx(
            out_abs,
            expected_slides=len(per_slide_stats),
            expected_w_emu=slide_w_emu,
            expected_h_emu=slide_h_emu,
        )
        for st in per_slide_stats:
            dropped = st.get("dropped_images") or []
            if dropped:
                srcs = [str(d.get("src") or "<empty>") for d in dropped[:4]]
                audit["issues"].append(
                    f"Slide {st['slide']}: dropped {len(dropped)} unloaded <img> element(s) during PPTX export ({srcs!r})"
                )
        if audit["issues"]:
            audit["ok"] = False
        result["audit"] = audit
        result["ok"] = bool(audit.get("ok"))
    return result


_BLOCKED_EXTERNAL_FONT_HOSTS = (
    "fonts.googleapis.com",
    "fonts.gstatic.com",
    "use.typekit.net",
    "p.typekit.net",
    "fonts.bunny.net",
    "fast.fonts.net",
    "fonts.loli.net",
    "fonts.font.im",
    "fonts.cat.net",
)


def _attach_external_font_guard(context: Any) -> None:
    """Abort slow/blocked external webfont requests during local Chromium capture."""
    def _block_ext_fonts(route: Any) -> None:
        req = route.request
        req_url = str(getattr(req, "url", "") or "").lower()
        is_local = req_url.startswith(
            ("http://127.0.0.1", "http://localhost", "data:", "blob:", "file:")
        )
        res_type = str(getattr(req, "resource_type", "") or "").lower()
        if not is_local and (
            res_type == "font"
            or any(h in req_url for h in _BLOCKED_EXTERNAL_FONT_HOSTS)
        ):
            route.abort("blockedbyclient")
            return
        route.continue_()

    try:
        context.route("**/*", _block_ext_fonts)
    except Exception:
        pass


_WAIT_FOR_SLIDE_READY_JS = """async ([slideIdx, reusePage]) => {
    if (document.fonts && document.fonts.ready) {
        await Promise.race([document.fonts.ready, new Promise(r => setTimeout(r, 2500))]);
    }
    const activeSlide =
        document.querySelector(`.slide[data-slide="${slideIdx}"]`) ||
        document.querySelector(`[data-slide="${slideIdx}"]`) ||
        document.querySelector('.slide.is-active, .slide.active');
    const slideImgs = activeSlide ? Array.from(activeSlide.querySelectorAll('img')) : [];
    const docImgs = reusePage && activeSlide ? [] : Array.from(document.images || []);
    const allImgs = Array.from(new Set([...slideImgs, ...docImgs]));
    await Promise.all(allImgs.map(async (img) => {
        try {
            if (img.loading === 'lazy' || img.getAttribute('loading') === 'lazy') {
                img.loading = 'eager';
                img.setAttribute('loading', 'eager');
            }
            img.decoding = 'sync';
            const rawSrc = img.getAttribute('src') || '';
            if (img.complete && img.naturalWidth === 0 && rawSrc) {
                img.src = img.currentSrc || rawSrc;
            }
            if (!img.complete || img.naturalWidth === 0) {
                await new Promise((res) => {
                    const done = () => res();
                    img.addEventListener('load', done, { once: true });
                    img.addEventListener('error', done, { once: true });
                    setTimeout(done, 6000);
                });
            }
            if (img.complete && img.naturalWidth > 0 && typeof img.decode === 'function') {
                await Promise.race([img.decode().catch(() => {}), new Promise(r => setTimeout(r, 3000))]);
            }
        } catch (_) {}
    }));
    await Promise.race([
        new Promise(r => requestAnimationFrame(() => requestAnimationFrame(r))),
        new Promise(r => setTimeout(r, 500)),
    ]);
    if (typeof document.getAnimations === 'function') {
        for (const anim of document.getAnimations()) {
            try { anim.finish(); } catch (_) {}
        }
    }
}"""


def _select_slide(page, base_url: str, index: int, reuse_page: bool) -> None:
    if index > 1:
        selected = reuse_page and page.evaluate("""index => {
            if (typeof window.deckApi?.goTo !== 'function') return false;
            window.deckApi.goTo(index, {instant: true, revealAll: true});
            return window.deckApi.current?.() === index;
        }""", index)
        if not selected:
            reuse_page = False
            page.goto(f"{base_url}?slide={index}", wait_until="domcontentloaded", timeout=20000)
    page.evaluate(_WAIT_FOR_SLIDE_READY_JS, [index, reuse_page])
    if not reuse_page:
        page.wait_for_timeout(150)


def extract_manifest_from_html(
    html_path: Path,
    *,
    allowed_root: Path | None = None,
    block_external_network: bool = False,
    ratio: str | None = None,
    width: int | None = None,
    height: int | None = None,
) -> dict[str, Any]:
    """Extract a versioned slide manifest from an HTML deck using headless Chromium."""
    from playwright.sync_api import sync_playwright

    html_abs = html_path.resolve()
    if not html_abs.is_file():
        raise FileNotFoundError(f"HTML file not found: {html_abs}")

    serve_root, rel_url = _infer_serve_root(html_abs)
    boundary_root = allowed_root.resolve() if allowed_root is not None else serve_root.resolve()
    if not _is_within_root(html_abs, boundary_root):
        raise ValueError(f"HTML file escapes allowed_root: {html_abs}")
    if not _is_within_root(serve_root, boundary_root):
        serve_root = boundary_root
        rel_url = html_abs.relative_to(serve_root).as_posix()

    canvas_w, canvas_h = _detect_html_canvas_size(html_abs, width=width, height=height, ratio=ratio)
    server, port = _start_static_server(serve_root)
    slides_out: list[dict[str, Any]] = []

    try:
        with sync_playwright() as p:
            disable_sandbox = (os.environ.get("OIL_CHROMIUM_NO_SANDBOX") or "").strip().lower() == "true"
            chrome_args = ["--disable-gpu-sandbox", "--disable-dev-shm-usage", "--headless=new", "--hide-scrollbars"]
            browser = _launch_chromium(
                p,
                headless=True,
                chromium_sandbox=not disable_sandbox,
                args=chrome_args,
                executable_path=None,
                discover_system=True,
            )
            context_kwargs: dict[str, Any] = {
                "viewport": {"width": canvas_w, "height": canvas_h},
                "device_scale_factor": 2,
                "reduced_motion": "reduce",
            }
            if block_external_network:
                context_kwargs["service_workers"] = "block"
            context = browser.new_context(**context_kwargs)
            if block_external_network:
                local_origin = f"http://127.0.0.1:{port}/"

                def _restrict_route(route: Any) -> None:
                    req_url = str(route.request.url or "")
                    if (
                        req_url.startswith(local_origin)
                        or req_url.startswith("data:")
                        or req_url.startswith("blob:")
                    ):
                        route.continue_()
                    else:
                        route.abort()

                context.route("**/*", _restrict_route)
                if hasattr(context, "route_web_socket"):
                    context.route_web_socket("**/*", lambda ws: ws.close())
            else:
                _attach_external_font_guard(context)
            page = context.new_page()

            base_url = f"http://127.0.0.1:{port}/{rel_url}"
            page.goto(f"{base_url}?slide=1", wait_until="domcontentloaded", timeout=20000)
            doc_title = (page.title() or "").strip()
            slide_count = int(
                page.evaluate(
                    """() => {
                        const byData = document.querySelectorAll('.slide[data-slide], section[data-slide]');
                        if (byData.length > 0) return byData.length;
                        const byClass = document.querySelectorAll('section.slide, .slide');
                        return byClass.length || 1;
                    }"""
                )
            )

            for s_idx in range(1, slide_count + 1):
                _select_slide(page, base_url, s_idx, False)
                extracted = page.evaluate(_get_extract_slide_dom_js(), [s_idx, canvas_w, canvas_h])
                slides_out.append(extracted)

            context.close()
            browser.close()
    finally:
        server.shutdown()
        server.server_close()

    manifest_out: dict[str, Any] = {
        "manifest_version": MANIFEST_VERSION,
        "canvas": {"width": canvas_w, "height": canvas_h},
        "slides": slides_out,
    }
    if doc_title:
        manifest_out["title"] = doc_title
    return manifest_out


def compile_html_to_pptx(
    html_path: Path,
    out_path: Path,
    *,
    do_audit: bool = True,
    allowed_root: Path | None = None,
    block_external_network: bool = False,
    ratio: str | None = None,
    width: int | None = None,
    height: int | None = None,
    font_profile: str = "auto",
    wrap_mode: str = "reflow",
    reuse_page: bool = False,
    capture_dpr: float = 1.5,
    template_path: Path | str | None = None,
    template_layout: str | None = None,
    slide_layout_hints: dict[int, str] | None = None,
    slide_roles: dict[int, str] | None = None,
    deck_palette: dict[str, Any] | None = None,
    only_slides: set[int] | None = None,
    cached_manifest: dict[str, Any] | None = None,
    save_manifest_path: Path | None = None,
) -> dict[str, Any]:
    from playwright.sync_api import sync_playwright

    html_abs = html_path.resolve()
    if not html_abs.is_file():
        raise FileNotFoundError(f"HTML file not found: {html_abs}")

    out_abs = out_path.resolve()
    out_abs.parent.mkdir(parents=True, exist_ok=True)
    serve_root, rel_url = _infer_serve_root(html_abs)
    boundary_root = allowed_root.resolve() if allowed_root is not None else serve_root.resolve()
    if not _is_within_root(html_abs, boundary_root):
        raise ValueError(f"HTML file escapes allowed_root: {html_abs}")
    if not _is_within_root(serve_root, boundary_root):
        serve_root = boundary_root
        rel_url = html_abs.relative_to(serve_root).as_posix()

    canvas_w, canvas_h = _detect_html_canvas_size(html_abs, width=width, height=height, ratio=ratio)
    prs, blank_layout, canvas_w, canvas_h, slide_w_emu, slide_h_emu, template_info = _init_presentation_canvas(
        canvas_w=canvas_w,
        canvas_h=canvas_h,
        template_path=template_path,
        template_layout=template_layout,
        deck_palette=deck_palette,
        font_profile=font_profile,
        override_size=bool(width is not None or height is not None),
    )

    server, port = _start_static_server(serve_root)
    per_slide_stats: list[dict[str, Any]] = []

    try:
        with tempfile.TemporaryDirectory(prefix="html2pptx-") as tmp_str:
            tmp_dir = Path(tmp_str)
            resolver = _ManifestAssetResolver(
                None,
                tmp_dir,
                serve_root=serve_root,
                port=port,
                allowed_root=boundary_root,
            )
            with sync_playwright() as p:
                disable_sandbox = (os.environ.get("OIL_CHROMIUM_NO_SANDBOX") or "").strip().lower() == "true"
                chrome_args = ["--disable-gpu-sandbox", "--disable-dev-shm-usage", "--headless=new", "--hide-scrollbars"]
                browser = _launch_chromium(
                    p,
                    headless=True,
                    chromium_sandbox=not disable_sandbox,
                    args=chrome_args,
                    executable_path=None,
                    discover_system=True,
                )
                context_kwargs: dict[str, Any] = {
                    "viewport": {"width": canvas_w, "height": canvas_h},
                    "device_scale_factor": max(1.0, min(2.0, float(capture_dpr))),
                    "reduced_motion": "reduce",
                }
                if block_external_network:
                    context_kwargs["service_workers"] = "block"
                context = browser.new_context(**context_kwargs)
                if block_external_network:
                    local_origin = f"http://127.0.0.1:{port}/"

                    def _restrict_route(route: Any) -> None:
                        req_url = str(route.request.url or "")
                        if (
                            req_url.startswith(local_origin)
                            or req_url.startswith("data:")
                            or req_url.startswith("blob:")
                        ):
                            route.continue_()
                        else:
                            route.abort()

                    context.route("**/*", _restrict_route)
                    if hasattr(context, "route_web_socket"):
                        context.route_web_socket("**/*", lambda ws: ws.close())
                else:
                    _attach_external_font_guard(context)
                page = context.new_page()

                base_url = f"http://127.0.0.1:{port}/{rel_url}"
                page.goto(f"{base_url}?slide=1", wait_until="domcontentloaded", timeout=20000)
                doc_title = (page.title() or "").strip()
                slide_count = int(
                    page.evaluate(
                        """() => {
                            const byData = document.querySelectorAll('.slide[data-slide], section[data-slide]');
                            if (byData.length > 0) return byData.length;
                            const byClass = document.querySelectorAll('section.slide, .slide');
                            return byClass.length || 1;
                        }"""
                    )
                )

                dom_snapshot = page.evaluate(
                    """() => {
                        const headHtml = document.head ? document.head.innerHTML : '';
                        const bodyAttrs = document.body ? Array.from(document.body.attributes).map(a => a.name + '=' + a.value).sort().join('|') : '';
                        const nodes = Array.from(document.querySelectorAll('.slide[data-slide], section[data-slide]'));
                        const slides = nodes.length > 0 ? nodes : Array.from(document.querySelectorAll('section.slide, .slide'));
                        return {
                            globalMarkup: headHtml + '||' + bodyAttrs,
                            slideMarkups: slides.map(s => s.outerHTML || ''),
                        };
                    }"""
                )
                tpl_sig = ""
                if template_path is not None:
                    try:
                        tp_abs = Path(template_path).resolve()
                        tpl_sig = f"{tp_abs}:{hashlib.sha256(tp_abs.read_bytes()).hexdigest()}:{template_layout or ''}"
                    except OSError:
                        tpl_sig = str(template_path)
                global_fp = hashlib.sha256(
                    json.dumps(
                        {
                            "global": dom_snapshot.get("globalMarkup") or "",
                            "canvas": [canvas_w, canvas_h],
                            "font_profile": font_profile,
                            "wrap_mode": wrap_mode,
                            "capture_dpr": round(float(capture_dpr), 3),
                            "template": tpl_sig,
                            "palette": deck_palette or {},
                        },
                        sort_keys=True,
                        ensure_ascii=False,
                    ).encode("utf-8")
                ).hexdigest()
                raw_slide_markups = dom_snapshot.get("slideMarkups") or []
                slide_fps: dict[str, str] = {
                    str(idx): hashlib.sha256(str(raw_slide_markups[idx - 1]).encode("utf-8")).hexdigest()
                    for idx in range(1, min(slide_count, len(raw_slide_markups)) + 1)
                }

                prev_morph_ids: set[str] = set()
                morph_chapter = 0
                cached_by_idx: dict[int, dict[str, Any]] = {}
                cached_slide_fps: dict[str, str] = {}
                incremental_used = False
                if (
                    only_slides
                    and isinstance(cached_manifest, dict)
                    and cached_manifest.get("global_fingerprint") == global_fp
                    and isinstance(cached_manifest.get("slides"), list)
                    and len(cached_manifest["slides"]) == slide_count
                ):
                    c_canvas = cached_manifest.get("canvas") or {}
                    c_sfps = cached_manifest.get("slide_fingerprints")
                    if (
                        int(c_canvas.get("width") or 0) == canvas_w
                        and int(c_canvas.get("height") or 0) == canvas_h
                        and isinstance(c_sfps, dict)
                    ):
                        for c_sl in cached_manifest["slides"]:
                            if not isinstance(c_sl, dict):
                                continue
                            sid_val = c_sl.get("slideIdx")
                            if type(sid_val) is int and 1 <= sid_val <= slide_count:
                                cached_by_idx[sid_val] = c_sl
                        if set(cached_by_idx.keys()) == set(range(1, slide_count + 1)):
                            cached_slide_fps = {str(k): str(v) for k, v in c_sfps.items()}
                            incremental_used = True
                extracted_slides_cache: list[dict[str, Any]] = []

                for s_idx in range(1, slide_count + 1):
                    can_reuse = (
                        incremental_used
                        and s_idx not in only_slides
                        and slide_fps.get(str(s_idx)) is not None
                        and cached_slide_fps.get(str(s_idx)) == slide_fps.get(str(s_idx))
                        and not cached_by_idx[s_idx].get("captureRequests")
                    )
                    if can_reuse:
                        extracted = cached_by_idx[s_idx]
                    else:
                        _select_slide(page, base_url, s_idx, reuse_page)
                        extracted = page.evaluate(_get_extract_slide_dom_js(), [s_idx, canvas_w, canvas_h])
                    extracted_slides_cache.append(extracted)
                    page_layout = blank_layout
                    if template_path is not None and template_info is not None:
                        from ooxml_theme import resolve_slide_layout

                        page_layout = resolve_slide_layout(
                            prs,
                            template_info,
                            page=s_idx,
                            total=slide_count,
                            slide_layout_hint=(slide_layout_hints or {}).get(s_idx),
                            slide_role=(slide_roles or {}).get(s_idx),
                            default_layout=blank_layout,
                            explicit_global_layout=bool(template_layout),
                        )
                    if s_idx > 1 and str(extracted.get("transition") or "auto").strip().lower() in ("fade", "crossfade", "dissolve"):
                        morph_chapter += 1
                    stats, prev_morph_ids = _build_slide_from_extracted(
                        prs,
                        page_layout,
                        s_idx,
                        extracted,
                        canvas_w=canvas_w,
                        canvas_h=canvas_h,
                        tmp_dir=tmp_dir,
                        resolver=resolver,
                        prev_morph_ids=prev_morph_ids,
                        page=page,
                        font_profile=font_profile,
                        wrap_mode=wrap_mode,
                        using_template=template_path is not None,
                        morph_chapter=morph_chapter,
                    )
                    per_slide_stats.append(stats)

                context.close()
                browser.close()
    finally:
        server.shutdown()
        server.server_close()

    if save_manifest_path is not None:
        try:
            save_manifest_path.parent.mkdir(parents=True, exist_ok=True)
            save_manifest_path.write_text(
                json.dumps(
                    {
                        "manifest_version": MANIFEST_VERSION,
                        "global_fingerprint": global_fp,
                        "slide_fingerprints": slide_fps,
                        "title": doc_title,
                        "canvas": {"width": canvas_w, "height": canvas_h},
                        "slides": extracted_slides_cache,
                    },
                    ensure_ascii=False,
                ),
                encoding="utf-8",
            )
        except OSError:
            pass

    _sanitize_pptx_doc_props(
        prs,
        title=doc_title or None,
        canvas_w=canvas_w,
        canvas_h=canvas_h,
        fallback_stem=out_abs.stem,
    )
    prs.save(str(out_abs))
    result: dict[str, Any] = {
        "ok": True,
        "html": str(html_abs),
        "out": str(out_abs),
        "bytes": out_abs.stat().st_size,
        "canvas": {"width": canvas_w, "height": canvas_h},
        "slide_count": len(per_slide_stats),
        "compiled_slides": per_slide_stats,
    }
    if do_audit:
        audit = audit_compiled_pptx(
            out_abs,
            expected_slides=len(per_slide_stats),
            expected_w_emu=slide_w_emu,
            expected_h_emu=slide_h_emu,
        )
        for st in per_slide_stats:
            dropped = st.get("dropped_images") or []
            if dropped:
                srcs = [str(d.get("src") or "<empty>") for d in dropped[:4]]
                audit["issues"].append(
                    f"Slide {st['slide']}: dropped {len(dropped)} unloaded <img> element(s) during PPTX export ({srcs!r})"
                )
        if audit["issues"]:
            audit["ok"] = False
        result["audit"] = audit
        result["ok"] = bool(audit.get("ok"))
    return result


def main() -> int:
    _configure_utf8_stdio()
    parser = argparse.ArgumentParser(
        description="Compile any HTML slide deck (16:9, 3:4, 9:16, 1:1) or pre-extracted slide manifest to natively editable PPTX."
    )
    parser.add_argument("--html", type=Path, default=None, help="Path to multi-slide web/index.html")
    parser.add_argument(
        "--from-manifest",
        dest="from_manifest",
        type=Path,
        default=None,
        help="Path to pre-extracted slide manifest JSON (builds PPTX without launching a browser)",
    )
    parser.add_argument(
        "--assets-dir",
        dest="assets_dir",
        type=Path,
        default=None,
        help="Optional root directory for resolving relative asset paths when using --from-manifest",
    )
    parser.add_argument("--out", type=Path, required=True, help="Output .pptx file path")
    parser.add_argument(
        "--ratio",
        "--aspect-ratio",
        dest="ratio",
        type=str,
        default=None,
        help="Optional canvas aspect ratio override (16:9, 3:4, 9:16, 1:1)",
    )
    parser.add_argument("--width", type=int, default=None, help="Optional canvas width override (px)")
    parser.add_argument("--height", type=int, default=None, help="Optional canvas height override (px)")
    parser.add_argument(
        "--font-profile",
        dest="font_profile",
        choices=("auto", "windows", "macos", "cross-platform"),
        default="auto",
        help="Target font mapping profile (default: auto)",
    )
    parser.add_argument(
        "--wrap-mode",
        dest="wrap_mode",
        choices=("reflow", "exact"),
        default="reflow",
        help="Text wrapping mode: reflow merges soft-wrapped lines into editable paragraphs; exact keeps 1 paragraph per visual line (default: reflow)",
    )
    parser.add_argument("--template", type=Path, default=None, help="Optional official .pptx template to inherit master/theme/layout")
    parser.add_argument("--template-layout", dest="template_layout", type=str, default=None, help="Optional layout name hint when using --template")
    parser.add_argument("--audit", action="store_true", help="Re-open saved PPTX and audit shapes/text boxes")
    parser.add_argument("--json", action="store_true", help="Print JSON summary to stdout")
    args = parser.parse_args()

    if args.from_manifest is None and args.html is None:
        parser.error("one of the arguments --html or --from-manifest is required")

    if args.from_manifest is not None:
        manifest_path = args.from_manifest.resolve()
        if not manifest_path.is_file():
            raise FileNotFoundError(f"Manifest file not found: {manifest_path}")
        manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
        if args.assets_dir is not None:
            assets_root = args.assets_dir.resolve()
        elif args.html is not None and args.html.resolve().is_file():
            assets_root, _ = _infer_serve_root(args.html.resolve())
        elif isinstance(manifest.get("assets_dir"), str) and manifest["assets_dir"].strip():
            assets_root = Path(manifest["assets_dir"]).resolve()
        else:
            parent = manifest_path.parent
            if parent.name in ("web", "dist", "verify") and parent.parent != parent:
                assets_root = parent.parent
            else:
                assets_root = parent
        res = build_pptx_from_manifest(
            manifest,
            assets_root,
            args.out,
            do_audit=args.audit or True,
            font_profile=args.font_profile,
            wrap_mode=args.wrap_mode,
            template_path=args.template,
            template_layout=args.template_layout,
        )
    else:
        res = compile_html_to_pptx(
            args.html,
            args.out,
            do_audit=args.audit or True,
            ratio=args.ratio,
            width=args.width,
            height=args.height,
            font_profile=args.font_profile,
            wrap_mode=args.wrap_mode,
            template_path=args.template,
            template_layout=args.template_layout,
        )

    if args.json:
        print(json.dumps(res, ensure_ascii=False, indent=2))
    else:
        print(f"html_to_pptx: ok={res['ok']} slides={res['slide_count']} out={res['out']} ({res['bytes']} bytes)")
        if not res["ok"]:
            for iss in (res.get("audit") or {}).get("issues", []):
                print(f"  ISSUE: {iss}", file=sys.stderr)
    return 0 if res["ok"] else 1


if __name__ == "__main__":
    raise SystemExit(main())
