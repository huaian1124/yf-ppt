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

def parse_css_color(color_str: str | None) -> tuple[RGBColor, float] | None:
    """Parse CSS rgb()/rgba()/#hex into (RGBColor, alpha_0_to_1). Returns None if invalid/transparent."""
    if not color_str:
        return None
    s = color_str.strip()
    if not s or s.lower() == "transparent":
        return None
    if s.startswith("#"):
        hx = s.lstrip("#")
        if len(hx) == 3:
            hx = "".join(c * 2 for c in hx)
        if len(hx) == 6:
            return RGBColor(int(hx[0:2], 16), int(hx[2:4], 16), int(hx[4:6], 16)), 1.0
        if len(hx) == 8:
            return RGBColor(int(hx[0:2], 16), int(hx[2:4], 16), int(hx[4:6], 16)), int(hx[6:8], 16) / 255.0
        return None
    m = re.match(
        r"rgba?\(\s*([\d.]+)\s*[,\s]\s*([\d.]+)\s*[,\s]\s*([\d.]+)\s*(?:[,/]\s*([\d.]+%?)\s*)?\)",
        s,
        re.I,
    )
    if m:
        r = max(0, min(255, round(float(m.group(1)))))
        g = max(0, min(255, round(float(m.group(2)))))
        b = max(0, min(255, round(float(m.group(3)))))
        a_raw = m.group(4)
        if a_raw is None:
            a = 1.0
        elif a_raw.endswith("%"):
            a = max(0.0, min(1.0, float(a_raw[:-1]) / 100.0))
        else:
            a = max(0.0, min(1.0, float(a_raw)))
        return RGBColor(r, g, b), a
    return None


_CSS_GRAD_SIDE_ANGLES: dict[str, float] = {
    "to top": 0.0,
    "to top right": 45.0,
    "to right top": 45.0,
    "to right": 90.0,
    "to bottom right": 135.0,
    "to right bottom": 135.0,
    "to bottom": 180.0,
    "to bottom left": 225.0,
    "to left bottom": 225.0,
    "to left": 270.0,
    "to top left": 315.0,
    "to left top": 315.0,
}

_SVG_BLIP_EXT_URI = "{96DAC541-7B7A-43D3-8B79-37D633B846F1}"
_ASVG_NS = "http://schemas.microsoft.com/office/drawing/2016/SVG/main"
_R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def _split_css_top_level_commas(text: str) -> list[str]:
    parts: list[str] = []
    buf: list[str] = []
    depth = 0
    for ch in text:
        if ch == "(":
            depth += 1
            buf.append(ch)
        elif ch == ")":
            depth = max(0, depth - 1)
            buf.append(ch)
        elif ch == "," and depth == 0:
            parts.append("".join(buf).strip())
            buf = []
        else:
            buf.append(ch)
    tail = "".join(buf).strip()
    if tail:
        parts.append(tail)
    return parts


def parse_css_linear_gradient(css_bg: str | None) -> dict[str, Any] | None:
    """将单一 CSS linear-gradient(...) 解析为 OOXML 角度与色标数组；不支持复杂语法时返回 None 回退截图。"""
    if not css_bg or not isinstance(css_bg, str):
        return None
    s = css_bg.strip()
    m = re.fullmatch(r"linear-gradient\((.*)\)", s, re.I | re.S)
    if not m:
        return None
    tokens = _split_css_top_level_commas(m.group(1))
    if len(tokens) < 2:
        return None

    css_deg = 180.0
    first = tokens[0].strip().lower()
    norm_first = re.sub(r"\s+", " ", first)
    stop_tokens = tokens
    if norm_first in _CSS_GRAD_SIDE_ANGLES:
        css_deg = _CSS_GRAD_SIDE_ANGLES[norm_first]
        stop_tokens = tokens[1:]
    else:
        ang_m = re.fullmatch(r"(-?(?:\d+(?:\.\d+)?|\.\d+))(deg|rad|grad|turn)", first, re.I)
        if ang_m:
            val = float(ang_m.group(1))
            unit = ang_m.group(2).lower()
            if unit == "deg":
                css_deg = val
            elif unit == "rad":
                css_deg = math.degrees(val)
            elif unit == "grad":
                css_deg = val * 0.9
            elif unit == "turn":
                css_deg = val * 360.0
            stop_tokens = tokens[1:]

    if len(stop_tokens) < 2:
        return None

    raw_stops: list[tuple[RGBColor | None, float, float | None]] = []
    color_re = re.compile(
        r"^(rgba?\([^)]+\)|#[0-9a-fA-F]{3,8}|transparent)(?:\s+(-?(?:\d+(?:\.\d+)?|\.\d+)%))?(?:\s+(-?(?:\d+(?:\.\d+)?|\.\d+)%))?$",
        re.I,
    )
    for tok in stop_tokens:
        cm = color_re.fullmatch(tok.strip())
        if not cm:
            return None
        c_str = cm.group(1).strip()
        if c_str.lower() == "transparent":
            rgb_col: RGBColor | None = None
            alpha = 0.0
        else:
            parsed = parse_css_color(c_str)
            if parsed is None:
                return None
            rgb_col, alpha = parsed
        pos1 = max(0.0, min(1.0, float(cm.group(2)[:-1]) / 100.0)) if cm.group(2) else None
        raw_stops.append((rgb_col, alpha, pos1))
        if cm.group(3):
            pos2 = max(0.0, min(1.0, float(cm.group(3)[:-1]) / 100.0))
            raw_stops.append((rgb_col, alpha, pos2))

    # 透明色标沿用最近不透明色标的 RGB，避免 PowerPoint 渐变出现发灰中段
    resolved_rgb: list[RGBColor] = []
    for i, (rgb_col, _a, _p) in enumerate(raw_stops):
        if rgb_col is not None:
            resolved_rgb.append(rgb_col)
            continue
        neighbor = None
        for dist in range(1, len(raw_stops)):
            if i + dist < len(raw_stops) and raw_stops[i + dist][0] is not None:
                neighbor = raw_stops[i + dist][0]
                break
            if i - dist >= 0 and raw_stops[i - dist][0] is not None:
                neighbor = raw_stops[i - dist][0]
                break
        resolved_rgb.append(neighbor if neighbor is not None else RGBColor(0, 0, 0))

    # 补齐首尾与中间缺省位置（遵循 CSS 线性渐变均匀插值规范）
    positions: list[float | None] = [p for _, _, p in raw_stops]
    if positions[0] is None:
        positions[0] = 0.0
    if positions[-1] is None:
        positions[-1] = 1.0
    idx = 0
    while idx < len(positions):
        if positions[idx] is not None:
            idx += 1
            continue
        start = idx - 1
        end = idx
        while end < len(positions) and positions[end] is None:
            end += 1
        p0 = float(positions[start] or 0.0)
        p1 = float(positions[end] if positions[end] is not None else 1.0)
        span = end - start
        for k in range(1, span):
            positions[start + k] = p0 + (p1 - p0) * (k / span)
        idx = end

    # CSS 0deg 自下向上、90deg 自左向右；OOXML a:lin/@ang 0° 自左向右顺时针（1° = 60,000）
    ooxml_deg = (css_deg - 90.0) % 360.0
    stops = [
        {"rgb": resolved_rgb[i], "alpha": raw_stops[i][1], "pos": round(max(0.0, min(1.0, float(positions[i] or 0.0))), 5)}
        for i in range(len(raw_stops))
    ]
    return {"css_deg": css_deg, "ooxml_deg": ooxml_deg, "ooxml_ang": round(ooxml_deg * 60_000), "stops": stops}


def _apply_native_linear_gradient(shape: Any, grad_spec: dict[str, Any], eff_opacity: float = 1.0) -> None:
    """将解析后的 CSS 线性渐变以标准 OOXML <a:gradFill> 写入矢量形状。"""
    sp_pr = shape._element.spPr
    insert_idx: int | None = None
    for idx, child in enumerate(list(sp_pr)):
        tag = child.tag.rsplit("}", 1)[-1]
        if tag in ("noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill"):
            if insert_idx is None:
                insert_idx = idx
            sp_pr.remove(child)
    grad_fill = etree.Element(qn("a:gradFill"))
    grad_fill.set("rotWithShape", "1")
    gs_lst = etree.SubElement(grad_fill, qn("a:gsLst"))
    for st in grad_spec["stops"]:
        gs = etree.SubElement(gs_lst, qn("a:gs"))
        gs.set("pos", str(round(max(0.0, min(1.0, float(st["pos"]))) * 100_000)))
        srgb = etree.SubElement(gs, qn("a:srgbClr"))
        rgb: RGBColor = st["rgb"]
        srgb.set("val", f"{rgb[0]:02X}{rgb[1]:02X}{rgb[2]:02X}")
        alpha = max(0.0, min(1.0, float(st["alpha"]) * eff_opacity))
        if alpha < 0.999:
            a_el = etree.SubElement(srgb, qn("a:alpha"))
            a_el.set("val", str(round(alpha * 100_000)))
    lin = etree.SubElement(grad_fill, qn("a:lin"))
    lin.set("ang", str(int(grad_spec["ooxml_ang"]) % 21_600_000))
    lin.set("scaled", "1")

    if insert_idx is not None:
        sp_pr.insert(insert_idx, grad_fill)
    else:
        ln = sp_pr.find(qn("a:ln"))
        if ln is not None:
            sp_pr.insert(list(sp_pr).index(ln), grad_fill)
        else:
            sp_pr.append(grad_fill)


def _emit_native_linear_gradient_item(slide: Any, item: dict[str, Any]) -> Any | None:
    """将简单线性渐变容器直接输出为原生矢量形状（零位图），支持圆角、描边与透明度。"""
    if not item.get("nativeLinearGradient"):
        return None
    grad_spec = parse_css_linear_gradient(item.get("backgroundImage"))
    if grad_spec is None:
        return None
    r = item["rect"]
    x, y, w, h = float(r["x"]), float(r["y"]), float(r["w"]), float(r["h"])
    if w <= 0.2 or h <= 0.2:
        return None
    eff_op = float(item.get("opacity", 1.0))
    radius_px = float(item.get("radiusPx", 0.0))
    parsed_edges, uniform = _parse_item_borders(item)
    border_rgba = None
    border_width_px = 0.0
    border_style = "solid"
    if uniform:
        w0, c0, a0, s0 = parsed_edges["top"]
        border_rgba = (c0, a0)
        border_width_px = w0
        border_style = s0
    shape = add_native_shape(
        slide, x, y, w, h,
        fill_rgba=None,
        border_rgba=border_rgba,
        border_width_px=border_width_px,
        radius_px=radius_px,
        border_style=border_style,
    )
    _apply_native_linear_gradient(shape, grad_spec, eff_opacity=eff_op)
    if parsed_edges and not uniform:
        for side, (bw, bc, ba, bs) in parsed_edges.items():
            if side == "top":
                _add_styled_line(slide, x, y, x + w, y, bc, ba, bw, bs)
            elif side == "bottom":
                _add_styled_line(slide, x, y + h, x + w, y + h, bc, ba, bw, bs)
            elif side == "left":
                _add_styled_line(slide, x, y, x, y + h, bc, ba, bw, bs)
            elif side == "right":
                _add_styled_line(slide, x + w, y, x + w, y + h, bc, ba, bw, bs)
    return shape


def attach_svg_blip(slide: Any, pic_shape: Any, svg_markup: str | bytes | None) -> str | None:
    """为图片形状附加 Office 2019+/365/WPS 双轨原生 SVG 矢量扩展（保留原 PNG 作为旧版回退）。"""
    if pic_shape is None or not svg_markup:
        return None
    svg_bytes = svg_markup.encode("utf-8") if isinstance(svg_markup, str) else bytes(svg_markup)
    if not svg_bytes or len(svg_bytes) > 131_072 or b"<svg" not in svg_bytes.lower():
        return None
    blip = pic_shape._element.find(f"{qn('p:blipFill')}/{qn('a:blip')}")
    if blip is None:
        return None

    digest = hashlib.sha1(svg_bytes).hexdigest()[:14]
    pkg = slide.part.package
    cache: dict[str, Part] | None = getattr(pkg, "_yf_svg_part_cache", None)
    if cache is None:
        cache = {}
        setattr(pkg, "_yf_svg_part_cache", cache)
    svg_part = cache.get(digest)
    if svg_part is None:
        partname = PackURI(f"/ppt/media/image_svg_{digest}.svg")
        svg_part = Part(partname, "image/svg+xml", pkg, blob=svg_bytes)
        cache[digest] = svg_part

    r_id = slide.part.relate_to(svg_part, RT.IMAGE)
    ext_lst = blip.find(qn("a:extLst"))
    if ext_lst is None:
        ext_lst = etree.SubElement(blip, qn("a:extLst"))
    for old_ext in list(ext_lst.findall(qn("a:ext"))):
        if old_ext.get("uri") == _SVG_BLIP_EXT_URI:
            ext_lst.remove(old_ext)
    ext = etree.SubElement(ext_lst, qn("a:ext"))
    ext.set("uri", _SVG_BLIP_EXT_URI)
    svg_blip = etree.SubElement(ext, f"{{{_ASVG_NS}}}svgBlip", nsmap={"asvg": _ASVG_NS})
    svg_blip.set(f"{{{_R_NS}}}embed", r_id)
    return r_id


def _attach_alpha(element: Any, alpha: float) -> None:
    if alpha >= 0.999:
        return
    sf = element.find(qn("a:solidFill"))
    if sf is None:
        return
    srgb = sf.find(qn("a:srgbClr"))
    if srgb is None:
        return
    for old in srgb.findall(qn("a:alpha")):
        srgb.remove(old)
    a_el = etree.SubElement(srgb, qn("a:alpha"))
    a_el.set("val", str(round(max(0.0, min(1.0, alpha)) * 100_000)))


def _clear_shape_shadow(shape: Any) -> None:
    shape.shadow.inherit = False
    effect_ref = shape._element.find(f"{qn('p:style')}/{qn('a:effectRef')}")
    if effect_ref is not None:
        effect_ref.set("idx", "0")
    sp_pr = shape._element.spPr
    for eff in sp_pr.findall(qn("a:effectLst")):
        sp_pr.remove(eff)
    etree.SubElement(sp_pr, qn("a:effectLst"))


PPTX_SAFE_FORMATS = {"PNG", "JPEG", "GIF", "BMP", "TIFF"}
OPAQUE_JPEG_THRESHOLD_BYTES = 100_000
OPAQUE_JPEG_QUALITY = 85
OPAQUE_JPEG_SAVINGS_RATIO = 0.78


def _pil_has_real_alpha(im: Image.Image) -> bool:
    """Return True only when an image carries meaningful transparency (alpha < 252)."""
    if (
        "A" in im.getbands()
        or im.mode in ("RGBA", "LA", "PA")
        or "transparency" in im.info
    ):
        alpha = im.convert("RGBA").getchannel("A")
        lo, _ = alpha.getextrema()
        return bool(lo < 252)
    return False


def _save_optimal_pptx_image(
    im: Image.Image,
    target_dir: Path,
    key: str,
    *,
    has_alpha: bool | None = None,
    existing_png_path: Path | None = None,
) -> Path:
    """Save an image in a PPTX-safe format, compressing large opaque raster images to JPEG q=88 when smaller."""
    target_dir.mkdir(parents=True, exist_ok=True)
    real_alpha = _pil_has_real_alpha(im) if has_alpha is None else bool(has_alpha)
    if real_alpha:
        if existing_png_path is not None:
            return existing_png_path
        safe_png = target_dir / f"safe-{key}.png"
        if not safe_png.is_file():
            im.convert("RGBA").save(safe_png, format="PNG", optimize=True, compress_level=9)
        return safe_png

    safe_jpg = target_dir / f"safe-{key}.jpg"
    safe_png = target_dir / f"safe-{key}.png"
    if safe_jpg.is_file():
        return safe_jpg
    if existing_png_path is None and safe_png.is_file():
        return safe_png

    rgb = im.convert("RGB")
    if existing_png_path is not None:
        png_size = existing_png_path.stat().st_size
        if png_size <= OPAQUE_JPEG_THRESHOLD_BYTES:
            return existing_png_path
        jpg_buf = io.BytesIO()
        rgb.save(jpg_buf, format="JPEG", quality=OPAQUE_JPEG_QUALITY, optimize=True, progressive=True)
        jpg_bytes = jpg_buf.getvalue()
        if len(jpg_bytes) < int(png_size * OPAQUE_JPEG_SAVINGS_RATIO):
            safe_jpg.write_bytes(jpg_bytes)
            return safe_jpg
        return existing_png_path

    png_buf = io.BytesIO()
    rgb.save(png_buf, format="PNG", optimize=True, compress_level=9)
    png_bytes = png_buf.getvalue()
    if len(png_bytes) > OPAQUE_JPEG_THRESHOLD_BYTES:
        jpg_buf = io.BytesIO()
        rgb.save(jpg_buf, format="JPEG", quality=OPAQUE_JPEG_QUALITY, optimize=True, progressive=True)
        jpg_bytes = jpg_buf.getvalue()
        if len(jpg_bytes) < int(len(png_bytes) * OPAQUE_JPEG_SAVINGS_RATIO):
            safe_jpg.write_bytes(jpg_bytes)
            return safe_jpg
    safe_png.write_bytes(png_bytes)
    return safe_png


def _ensure_pptx_safe_image(
    path: Path,
    tmp_dir: Path | None = None,
    *,
    max_px: tuple[int, int] | None = None,
) -> Path:
    """Guarantee an image file is PPTX-safe and lightweight (opaque JPEG q=85 progressive + optional 1.5x slot cap).

    Preserves RGBA alpha losslessly as PNG and never downscales when max_px is None (e.g. full-bleed 2K backgrounds).
    """
    src_abs = path.resolve()
    target_dir = tmp_dir if tmp_dir is not None else Path(tempfile.gettempdir())
    with Image.open(src_abs) as im:
        fmt = (im.format or "").upper()
        st = src_abs.stat()
        max_tag = f"{max_px[0]}x{max_px[1]}" if max_px else "full"
        key = hashlib.sha1(f"{src_abs}:{st.st_mtime_ns}:{st.st_size}:{max_tag}".encode("utf-8")).hexdigest()[:16]

        # 对超过显示槽 1.15x 的不透明照片/大图执行等比 Lanczos 收敛（全幅背景不传 max_px，坚守 2K）
        if max_px is not None and fmt != "GIF":
            mw, mh = max(120, int(max_px[0])), max(120, int(max_px[1]))
            iw, ih = im.size
            if (iw > mw * 1.15 or ih > mh * 1.15) and not _pil_has_real_alpha(im):
                safe_jpg = target_dir / f"fit-{key}.jpg"
                if safe_jpg.is_file():
                    return safe_jpg
                scale = min(mw / max(1, iw), mh / max(1, ih))
                nw, nh = max(1, round(iw * scale)), max(1, round(ih * scale))
                resized = ImageOps.exif_transpose(im).convert("RGB").resize((nw, nh), Image.Resampling.LANCZOS)
                jpg_buf = io.BytesIO()
                resized.save(jpg_buf, format="JPEG", quality=OPAQUE_JPEG_QUALITY, optimize=True, progressive=True)
                jpg_bytes = jpg_buf.getvalue()
                if len(jpg_bytes) < st.st_size:
                    target_dir.mkdir(parents=True, exist_ok=True)
                    safe_jpg.write_bytes(jpg_bytes)
                    return safe_jpg

        if fmt in ("JPEG", "GIF"):
            return src_abs
        if fmt == "PNG":
            if st.st_size <= OPAQUE_JPEG_THRESHOLD_BYTES:
                return src_abs
            return _save_optimal_pptx_image(im, target_dir, key, existing_png_path=src_abs)
        return _save_optimal_pptx_image(im, target_dir, key)


def _prepare_bg_cover_image(
    img_path: Path,
    tmp_dir: Path,
    canvas_w: float = CANVAS_W_PX,
    canvas_h: float = CANVAS_H_PX,
) -> Path:
    """Ensure slide background image is PPTX-safe and center-cropped to the slide aspect if aspect differs > 6%."""
    safe_path = _ensure_pptx_safe_image(img_path, tmp_dir)
    target_ratio = float(canvas_w) / float(canvas_h)
    with Image.open(safe_path) as im:
        w, h = im.size
        if w <= 0 or h <= 0:
            return safe_path
        ratio = w / float(h)
        if abs(ratio - target_ratio) / target_ratio <= 0.06:
            return safe_path
        if ratio > target_ratio:
            new_w = max(1, int(round(h * target_ratio)))
            x0 = (w - new_w) // 2
            cropped = im.crop((x0, 0, x0 + new_w, h))
        else:
            new_h = max(1, int(round(w / target_ratio)))
            y0 = (h - new_h) // 2
            cropped = im.crop((0, y0, w, y0 + new_h))
        key = hashlib.sha1(f"cover:{int(canvas_w)}x{int(canvas_h)}:{safe_path}:{w}x{h}".encode("utf-8")).hexdigest()[:16]
        return _save_optimal_pptx_image(cropped, tmp_dir, f"bg-{int(canvas_w)}x{int(canvas_h)}-{key}")


def set_slide_solid_bg(slide: Any, rgb: RGBColor) -> None:
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = rgb


def set_slide_picture_bg(slide: Any, img_path: Path, tmp_dir: Path | None = None) -> None:
    """Set a locked native OOXML slide background (<p:bg><p:bgPr><a:blipFill>) with SHA-1 deduplication."""
    safe_path = _ensure_pptx_safe_image(img_path, tmp_dir)
    _, r_id = slide.part.get_or_add_image_part(str(safe_path))

    c_sld = slide._element.cSld
    for old_bg in c_sld.findall(qn("p:bg")):
        c_sld.remove(old_bg)

    bg_el = etree.Element(qn("p:bg"))
    bg_pr = etree.SubElement(bg_el, qn("p:bgPr"))
    blip_fill = etree.SubElement(bg_pr, qn("a:blipFill"))
    blip_fill.set("dpi", "0")
    blip_fill.set("rotWithShape", "1")
    blip = etree.SubElement(blip_fill, qn("a:blip"))
    blip.set(qn("r:embed"), r_id)
    stretch = etree.SubElement(blip_fill, qn("a:stretch"))
    etree.SubElement(stretch, qn("a:fillRect"))
    etree.SubElement(bg_pr, qn("a:effectLst"))

    # <p:bg> must precede <p:spTree> inside <p:cSld> per OOXML schema
    c_sld.insert(0, bg_el)


def add_native_shape(
    slide: Any,
    x: float,
    y: float,
    w: float,
    h: float,
    fill_rgba: tuple[RGBColor, float] | None = None,
    border_rgba: tuple[RGBColor, float] | None = None,
    border_width_px: float = 0.0,
    radius_px: float = 0.0,
    border_style: str = "solid",
    shape_kind: str | None = None,
) -> Any:
    min_side = max(1.0, min(w, h))
    aspect = (w / h) if h > 0 else 1.0
    is_diamond = str(shape_kind or "").strip().lower() == "diamond"
    is_oval = (not is_diamond) and (radius_px >= (min_side / 2.0) - 1.2) and (0.85 <= aspect <= 1.18)
    is_rounded = (not is_diamond) and (not is_oval) and (radius_px >= 1.5)

    if is_diamond:
        shape_type = MSO_SHAPE.DIAMOND
    elif is_oval:
        shape_type = MSO_SHAPE.OVAL
    elif is_rounded:
        shape_type = MSO_SHAPE.ROUNDED_RECTANGLE
    else:
        shape_type = MSO_SHAPE.RECTANGLE

    shape = slide.shapes.add_shape(
        shape_type,
        px_emu(x),
        px_emu(y),
        max(1, px_emu(w)),
        max(1, px_emu(h)),
    )
    if is_rounded:
        try:
            shape.adjustments[0] = min(0.5, max(0.0, float(radius_px) / min_side))
        except Exception:
            pass

    if fill_rgba and fill_rgba[1] > 0.01:
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill_rgba[0]
        _attach_alpha(shape.fill._xPr, fill_rgba[1])
    else:
        shape.fill.background()

    if border_rgba and border_rgba[1] > 0.01 and border_width_px > 0.1:
        shape.line.color.rgb = border_rgba[0]
        shape.line.width = Pt(max(0.35, border_width_px * PT_PER_PX))
        if border_style == "dashed":
            shape.line.dash_style = MSO_LINE_DASH_STYLE.DASH
        elif border_style == "dotted":
            shape.line.dash_style = MSO_LINE_DASH_STYLE.ROUND_DOT
        ln = shape._element.spPr.find(qn("a:ln"))
        if ln is not None:
            _attach_alpha(ln, border_rgba[1])
    else:
        shape.line.fill.background()

    _clear_shape_shadow(shape)
    return shape


def _add_styled_line(
    slide: Any,
    x1: float,
    y1: float,
    x2: float,
    y2: float,
    color_rgb: RGBColor,
    alpha: float,
    width_px: float,
    style: str = "solid",
) -> Any:
    conn = slide.shapes.add_connector(
        MSO_CONNECTOR.STRAIGHT,
        px_emu(x1),
        px_emu(y1),
        px_emu(x2),
        px_emu(y2),
    )
    conn.line.color.rgb = color_rgb
    conn.line.width = Pt(max(0.5, width_px * PT_PER_PX))
    if style == "dashed":
        conn.line.dash_style = MSO_LINE_DASH_STYLE.DASH
    elif style == "dotted":
        conn.line.dash_style = MSO_LINE_DASH_STYLE.ROUND_DOT
    ln = conn._element.spPr.find(qn("a:ln"))
    if ln is not None:
        _attach_alpha(ln, alpha)
    _clear_shape_shadow(conn)
    return conn


_EXPLICIT_SANS_FONTS: dict[str, str] = {
    "arial": "Arial",
    "segoe ui": "Segoe UI",
    "bahnschrift": "Bahnschrift",
    "din alternate": "DIN Alternate",
    "dengxian": "DengXian",
    "calibri": "Calibri",
    "verdana": "Verdana",
    "tahoma": "Tahoma",
    "trebuchet ms": "Trebuchet MS",
    "helvetica": "Helvetica",
    "helvetica neue": "Helvetica Neue",
}

_EXPLICIT_SERIF_FONTS: dict[str, str] = {
    "times new roman": "Times New Roman",
    "georgia": "Georgia",
    "cambria": "Cambria",
}

_EXPLICIT_MONO_FONTS: dict[str, str] = {
    "consolas": "Consolas",
    "courier new": "Courier New",
}

_EXPLICIT_CJK_FONTS: dict[str, str] = {
    "simsun": "SimSun",
    "simhei": "SimHei",
    "kaiti": "KaiTi",
    "fangsong": "FangSong",
    "dengxian": "DengXian",
    "hyzhongheiti": "HYZhongHeiTi",
    "microsoft yahei": "Microsoft YaHei",
    "pingfang sc": "PingFang SC",
    "hiragino sans gb": "Hiragino Sans GB",
    "noto sans sc": "Noto Sans SC",
    "noto serif sc": "Noto Serif SC",
    "source han sans": "Source Han Sans",
    "source han sans sc": "Source Han Sans",
    "source han sans cn": "Source Han Sans",
    "source han serif": "Source Han Serif",
    "source han serif sc": "Source Han Serif",
    "source han serif cn": "Source Han Serif",
    "stsong": "STSong",
    "stsongti-sc-black": "STSongti-SC-Black",
    "songti sc": "Songti SC",
    "stheiti": "STHeiti",
    "stkaiti": "STKaiti",
    "misans": "MiSans",
    "harmonyos sans sc": "HarmonyOS Sans SC",
    "alibaba puhuiti 3.0": "Alibaba PuHuiTi 3.0",
}


_MACOS_ONLY_CJK: set[str] = {
    "hiragino sans gb",
    "pingfang sc",
    "stsongti-sc-black",
    "stsongti-sc-bold",
    "stsongti-sc-regular",
    "songti sc",
    "stheiti",
    "stkaiti",
}

_INSTALLED_FONT_CACHE: set[str] | None = None


def _installed_font_stems() -> set[str]:
    """轻量缓存本机已安装字体文件名（小写去分隔符），避免跨平台写入不存在的幽灵字体名。"""
    global _INSTALLED_FONT_CACHE
    if _INSTALLED_FONT_CACHE is not None:
        return _INSTALLED_FONT_CACHE
    stems: set[str] = set()
    dirs = [Path("C:/Windows/Fonts"), Path.home() / "AppData/Local/Microsoft/Windows/Fonts"] if (
        sys.platform == "win32" or os.name == "nt"
    ) else [Path("/System/Library/Fonts"), Path("/Library/Fonts"), Path.home() / "Library/Fonts", Path("/usr/share/fonts")]
    for d in dirs:
        if not d.is_dir():
            continue
        try:
            for f in d.iterdir():
                if f.is_file():
                    stems.add(re.sub(r"[^a-z0-9]", "", f.stem.lower()))
        except OSError:
            continue
    _INSTALLED_FONT_CACHE = stems
    return stems


_LOCAL_FONT_STEM_ALIASES: dict[str, tuple[str, ...]] = {
    "microsoftyahei": ("msyh", "microsoftyahei"),
    "microsoftjhenghei": ("msjh", "microsoftjhenghei"),
    "dengxian": ("deng", "dengxian"),
    "notosanssc": ("notosanssc",),
    "notoserifsc": ("notoserifsc",),
    "notosanscjksc": ("notosanscjksc", "notosanscjk"),
    "notoserifcjksc": ("notoserifcjksc", "notoserifcjk"),
    "sourcehansanssc": ("sourcehansanssc", "sourcehansanscn"),
    "sourcehanserifsc": ("sourcehanserifsc", "sourcehanserifcn"),
}


def _has_local_font_hint(family: str) -> bool:
    key = re.sub(r"[^a-z0-9]", "", family.lower())
    if not key:
        return False
    stems = _installed_font_stems()
    if not stems:
        return True
    aliases = _LOCAL_FONT_STEM_ALIASES.get(key)
    if aliases:
        return any(any(alias in s for alias in aliases) for s in stems)
    return any(key in s for s in stems)


_EXPLICIT_CJK_PREFIXES: tuple[str, ...] = (
    "noto sans cjk",
    "noto serif cjk",
    "noto sans sc",
    "noto serif sc",
    "noto sans tc",
    "noto serif tc",
    "noto sans jp",
    "noto serif jp",
    "noto sans kr",
    "noto serif kr",
    "source han sans",
    "source han serif",
    "hiragino ",
    "pingfang ",
    "yu gothic",
    "yu mincho",
    "meiryo",
    "malgun gothic",
    "apple sd gothic",
    "microsoft yahei",
    "microsoft jhenghei",
    "nsimsun",
    "stfangsong",
    "wenquanyi",
    "lxgw",
    "alibaba puhuiti",
    "harmonyos sans",
)


def _find_explicit_cjk_font(tokens: list[str], resolved_profile: str = "cross-platform") -> str | None:
    """Return the first platform-valid explicit CJK font family name from a CSS font-family token list."""
    candidates: list[str] = []
    for raw_tok in tokens:
        low = raw_tok.lower()
        if resolved_profile == "windows" and low in _MACOS_ONLY_CJK:
            continue
        if low in _EXPLICIT_CJK_FONTS:
            candidates.append(_EXPLICIT_CJK_FONTS[low])
        elif any(low.startswith(pref) for pref in _EXPLICIT_CJK_PREFIXES):
            if resolved_profile == "windows" and low.startswith(("hiragino ", "pingfang ")):
                continue
            candidates.append(raw_tok)
        elif any("\u3040" <= ch <= "\u9fff" or "\uac00" <= ch <= "\ud7af" for ch in raw_tok):
            candidates.append(raw_tok)
    if not candidates:
        return None
    if resolved_profile == "windows":
        for cand in candidates:
            if _has_local_font_hint(cand):
                return cand
    return candidates[0]


def map_fonts(
    font_family_css: str,
    font_weight: int,
    *,
    font_profile: str = "auto",
) -> tuple[str, str, bool]:
    """Map CSS fontFamily + numeric fontWeight to cross-platform (latin_typeface, ea_typeface, bold)."""
    ff = (font_family_css or "").lower()
    bold = font_weight >= 600

    prof = (font_profile or "auto").strip().lower()
    if prof == "auto":
        if sys.platform == "win32" or os.name == "nt":
            resolved_profile = "windows"
        elif sys.platform == "darwin":
            resolved_profile = "macos"
        else:
            resolved_profile = "cross-platform"
    elif prof in ("windows", "macos", "cross-platform"):
        resolved_profile = prof
    else:
        resolved_profile = "cross-platform"

    tokens = [t.strip().strip("'\"").strip() for t in (font_family_css or "").split(",") if t.strip()]
    tokens_lower = [t.lower() for t in tokens]
    first_tok = tokens_lower[0] if tokens_lower else ""

    explicit_ea = _find_explicit_cjk_font(tokens, resolved_profile)

    # Preserve explicit standard cross-platform CSS fonts when listed first
    if first_tok in _EXPLICIT_MONO_FONTS:
        return _EXPLICIT_MONO_FONTS[first_tok], explicit_ea or "Microsoft YaHei", bold
    if first_tok in _EXPLICIT_SERIF_FONTS:
        default_serif_ea = (
            ("Noto Serif SC" if _has_local_font_hint("Noto Serif SC") else "SimSun")
            if resolved_profile == "windows"
            else ("SimSun" if resolved_profile == "cross-platform"
                  else ("STSongti-SC-Black" if font_weight >= 800 else "Songti SC"))
        )
        return _EXPLICIT_SERIF_FONTS[first_tok], explicit_ea or default_serif_ea, bold
    if first_tok == "arial black":
        return "Arial Black", explicit_ea or "Microsoft YaHei", True
    if first_tok in _EXPLICIT_SANS_FONTS:
        default_sans_ea = (
            "Noto Sans SC"
            if resolved_profile == "windows" and _has_local_font_hint("Noto Sans SC")
            else "Microsoft YaHei"
        )
        return _EXPLICIT_SANS_FONTS[first_tok], explicit_ea or default_sans_ea, bold

    # Check monospace
    if any(tok in ff for tok in ("menlo", "sf mono", "jetbrains mono", "fira code", "consolas", "courier new", "ui-monospace", "monospace")):
        ea_mono = explicit_ea or ("Noto Sans SC" if resolved_profile == "windows" and _has_local_font_hint("Noto Sans SC") else "Microsoft YaHei")
        if resolved_profile == "windows":
            return "Consolas", ea_mono, bold
        if resolved_profile == "cross-platform":
            return "Courier New", ea_mono, bold
        return "Menlo", ea_mono, bold

    # Check serif (ignore generic 'sans-serif' when checking for 'serif')
    ff_no_sans = ff.replace("sans-serif", "")
    if any(tok in ff_no_sans for tok in ("songti", "stsong", "georgia", "cambria", "fraunces", "instrument serif", "serif", "times", "simsun", "mincho", "fangsong", "wenkai")):
        if explicit_ea:
            return "Georgia", explicit_ea, bold
        if resolved_profile == "windows":
            ea_win = "Noto Serif SC" if _has_local_font_hint("Noto Serif SC") else "SimSun"
            return "Georgia", ea_win, bold
        if resolved_profile == "cross-platform":
            return "Georgia", "SimSun", bold
        ea = "STSongti-SC-Black" if font_weight >= 800 else "Songti SC"
        return "Georgia", ea, bold

    # Industrial / numeric display stack: prefer refined DIN-inspired Bahnschrift on Windows instead of clunky Arial Black
    ea_sans = explicit_ea or (
        "Noto Sans SC" if resolved_profile == "windows" and _has_local_font_hint("Noto Sans SC") else "Microsoft YaHei"
    )
    if any(tok in ff for tok in ("bahnschrift", "din ", "brandnumeric", "space grotesk")):
        if resolved_profile == "windows" and _has_local_font_hint("Bahnschrift"):
            return "Bahnschrift", ea_sans, bold
        if resolved_profile == "macos":
            return "DIN Alternate", ea_sans, bold
    if resolved_profile == "windows":
        return "Segoe UI", ea_sans, bold
    if resolved_profile == "cross-platform":
        return "Arial", ea_sans, bold
    return "Helvetica Neue", ea_sans, bold


def _set_run_fonts(run: Any, latin_typeface: str, ea_typeface: str, *, font_size_px: float = 0.0) -> None:
    r_pr = run._r.get_or_add_rPr()
    # 大字号展示标题与 KPI 数字自动启用字体内置 Kerning（12pt 阈值），显著提升排版呼吸感
    if font_size_px >= 28.0:
        r_pr.set("kern", "1200")
    latin = r_pr.find(qn("a:latin"))
    if latin is None:
        latin = etree.SubElement(r_pr, qn("a:latin"))
    latin.set("typeface", latin_typeface)

    ea = r_pr.find(qn("a:ea"))
    if ea is None:
        ea = etree.SubElement(r_pr, qn("a:ea"))
    ea.set("typeface", ea_typeface)


_SCRIPTS_DIR = Path(__file__).resolve().parents[2] / "scripts"
_DISPLAY_TRACKING_FN: Any = None


def _get_display_tracking_fn() -> Any:
    global _DISPLAY_TRACKING_FN
    if _DISPLAY_TRACKING_FN is None:
        if str(_SCRIPTS_DIR) not in sys.path:
            sys.path.insert(0, str(_SCRIPTS_DIR))
        try:
            from typography import compute_display_tracking_hundredths

            _DISPLAY_TRACKING_FN = compute_display_tracking_hundredths
        except ImportError:
            _DISPLAY_TRACKING_FN = False
    return _DISPLAY_TRACKING_FN if callable(_DISPLAY_TRACKING_FN) else None


def _set_run_letter_spacing_px(run: Any, ls_px: float) -> None:
    if abs(ls_px) < 0.05:
        return
    spc = round(ls_px * PT_PER_PX * 100.0)
    run._r.get_or_add_rPr().set("spc", str(spc))


def _run_style_signature(run_data: dict[str, Any]) -> tuple[Any, ...]:
    return (
        str(run_data.get("fontFamily", "")),
        round(float(run_data.get("fontSize", 24.0)), 2),
        int(run_data.get("fontWeight", 400)),
        str(run_data.get("fontStyle", "normal")).lower(),
        str(run_data.get("color", "")),
        round(float(run_data.get("opacity", 1.0)), 3),
        round(float(run_data.get("letterSpacingPx", 0.0)), 2),
        str(run_data.get("href", "")),
    )


def _coalesce_runs(runs: list[dict[str, Any]]) -> list[dict[str, Any]]:
    merged: list[dict[str, Any]] = []
    prev_sig: tuple[Any, ...] | None = None
    for r in runs:
        txt = str(r.get("text") or "")
        if not txt:
            continue
        sig = _run_style_signature(r)
        if merged and prev_sig == sig:
            merged[-1]["text"] = str(merged[-1]["text"]) + txt
        else:
            nr = dict(r)
            nr["text"] = txt
            merged.append(nr)
            prev_sig = sig
    return merged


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

MANIFEST_VERSION = 1
_VALID_MANIFEST_ITEM_KINDS = frozenset(
    {"box", "table", "transformed_visual", "gradient_box", "svg", "img", "text"}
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


def _is_within_root(candidate: Path, root: Path) -> bool:
    try:
        candidate.resolve().relative_to(root.resolve())
        return True
    except ValueError:
        return False


def _resolve_local_img_path(
    src: str,
    serve_root: Path,
    port: int,
    allowed_root: Path | None = None,
) -> Path | None:
    if not src or src.startswith("data:") or src.startswith("blob:") or "\0" in src:
        return None
    serve_abs = serve_root.resolve()
    boundary = allowed_root.resolve() if allowed_root is not None else serve_abs
    parsed = urllib.parse.urlparse(src)
    if parsed.scheme in ("http", "https"):
        # Static HTTP URLs resolve ONLY for the local render server's exact host and bound port.
        if parsed.scheme != "http" or parsed.hostname != "127.0.0.1" or parsed.port != port:
            return None
        rel = urllib.parse.unquote(parsed.path).lstrip("/")
    elif not parsed.scheme:
        if src.startswith("//"):
            return None
        rel = urllib.parse.unquote(parsed.path).lstrip("/")
    else:
        return None

    if not rel or "\0" in rel:
        return None
    parts = [p for p in rel.replace("\\", "/").split("/") if p]
    if not parts or any(p in (".", "..") for p in parts):
        return None

    cand = (serve_abs / Path(*parts)).resolve()
    if not _is_within_root(cand, serve_abs) or not _is_within_root(cand, boundary):
        return None
    if cand.is_file():
        return cand
    return None


def _emit_box_item(slide: Any, item: dict[str, Any]) -> None:
    r = item["rect"]
    x, y, w, h = float(r["x"]), float(r["y"]), float(r["w"]), float(r["h"])
    if w <= 0.2 or h <= 0.2:
        return

    eff_op = float(item.get("opacity", 1.0))
    radius_px = float(item.get("radiusPx", 0.0))
    shape_kind = str(item.get("shape") or "").strip().lower() or None

    fill_rgba = None
    bg_parsed = parse_css_color(item.get("backgroundColor"))
    if bg_parsed:
        bg_alpha = bg_parsed[1] * eff_op
        if bg_alpha > 0.01:
            fill_rgba = (bg_parsed[0], bg_alpha)

    borders = item.get("borders") or {}
    border_styles = item.get("borderStyles") or {}
    parsed_edges: dict[str, tuple[float, RGBColor, float, str]] = {}
    for side in ("top", "right", "bottom", "left"):
        bw, bcol = borders.get(side, [0, ""])
        bstyle = str(border_styles.get(side) or "solid").lower()
        bw_f = float(bw or 0.0)
        if bw_f > 0.1:
            bp = parse_css_color(bcol)
            if bp and bp[1] * eff_op > 0.01:
                parsed_edges[side] = (bw_f, bp[0], bp[1] * eff_op, bstyle)

    # Check if all 4 edges are uniform
    uniform_border = False
    if len(parsed_edges) == 4:
        vals = list(parsed_edges.values())
        w0, c0, a0, s0 = vals[0]
        if all(abs(vw - w0) < 0.2 and vc == c0 and abs(va - a0) < 0.02 and vs == s0 for vw, vc, va, vs in vals[1:]):
            uniform_border = True

    if uniform_border:
        w0, c0, a0, s0 = parsed_edges["top"]
        add_native_shape(
            slide,
            x,
            y,
            w,
            h,
            fill_rgba=fill_rgba,
            border_rgba=(c0, a0),
            border_width_px=w0,
            radius_px=radius_px,
            border_style=s0,
            shape_kind=shape_kind,
        )
        return

    # Common 3+1 accent-edge card optimization: 3 identical edges + 1 solid accent edge -> 2 shapes instead of 5
    if len(parsed_edges) == 4:
        sides = ("top", "right", "bottom", "left")
        def _same_edge(a: tuple, b: tuple) -> bool:
            return abs(a[0] - b[0]) < 0.2 and a[1] == b[1] and abs(a[2] - b[2]) < 0.02 and a[3] == b[3]
        for accent_side in sides:
            others = [s for s in sides if s != accent_side]
            base = parsed_edges[others[0]]
            if all(_same_edge(parsed_edges[s], base) for s in others[1:]):
                bw_a, rgb_a, alpha_a, style_a = parsed_edges[accent_side]
                if style_a not in ("dashed", "dotted") and bw_a >= base[0]:
                    add_native_shape(
                        slide, x, y, w, h,
                        fill_rgba=fill_rgba,
                        border_rgba=(base[1], base[2]),
                        border_width_px=base[0],
                        radius_px=radius_px,
                        border_style=base[3],
                        shape_kind=shape_kind,
                    )
                    r_inset_y = min(radius_px * 0.75, h * 0.18) if radius_px > 1.0 else 0.0
                    r_inset_x = min(radius_px * 0.75, w * 0.18) if radius_px > 1.0 else 0.0
                    bar_rad = min(bw_a * 0.5, 4.0) if radius_px > 1.0 else 0.0
                    if accent_side == "top":
                        add_native_shape(slide, x + r_inset_x, y, max(2.0, w - 2.0 * r_inset_x), bw_a, fill_rgba=(rgb_a, alpha_a), radius_px=bar_rad)
                    elif accent_side == "bottom":
                        add_native_shape(slide, x + r_inset_x, y + h - bw_a, max(2.0, w - 2.0 * r_inset_x), bw_a, fill_rgba=(rgb_a, alpha_a), radius_px=bar_rad)
                    elif accent_side == "left":
                        add_native_shape(slide, x, y + r_inset_y, bw_a, max(2.0, h - 2.0 * r_inset_y), fill_rgba=(rgb_a, alpha_a), radius_px=bar_rad)
                    elif accent_side == "right":
                        add_native_shape(slide, x + w - bw_a, y + r_inset_y, bw_a, max(2.0, h - 2.0 * r_inset_y), fill_rgba=(rgb_a, alpha_a), radius_px=bar_rad)
                    return

    # Otherwise emit fill shape first (if any), then crisp individual edge bars or dashed lines
    if fill_rgba:
        add_native_shape(
            slide,
            x,
            y,
            w,
            h,
            fill_rgba=fill_rgba,
            border_rgba=None,
            border_width_px=0.0,
            radius_px=radius_px,
            shape_kind=shape_kind,
        )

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


def _set_cell_border_xml(
    tc_pr: Any,
    tag_name: str,
    width_px: float,
    color_css: str,
    style: str,
    eff_op: float,
) -> None:
    for old in tc_pr.findall(qn(tag_name)):
        tc_pr.remove(old)
    ln = etree.SubElement(tc_pr, qn(tag_name))
    parsed = parse_css_color(color_css) if width_px > 0.1 else None
    if parsed and parsed[1] * eff_op > 0.01:
        rgb, alpha = parsed[0], parsed[1] * eff_op
        ln.set("w", str(max(6350, round(width_px * PT_PER_PX * 12700))))
        ln.set("cap", "flat")
        ln.set("cmpd", "sng")
        ln.set("algn", "ctr")
        sf = etree.SubElement(ln, qn("a:solidFill"))
        srgb = etree.SubElement(sf, qn("a:srgbClr"))
        srgb.set("val", f"{rgb[0]:02X}{rgb[1]:02X}{rgb[2]:02X}")
        if alpha < 0.995:
            a_el = etree.SubElement(srgb, qn("a:alpha"))
            a_el.set("val", str(max(1000, min(100000, round(alpha * 100000)))))
        prst = etree.SubElement(ln, qn("a:prstDash"))
        if style == "dashed":
            prst.set("val", "dash")
        elif style == "dotted":
            prst.set("val", "sysDot")
        else:
            prst.set("val", "solid")
    else:
        etree.SubElement(ln, qn("a:noFill"))


def _emit_table_item(slide: Any, item: dict[str, Any], *, font_profile: str = "auto") -> Any:
    """Emit a native PowerPoint table object (<a:tbl>) preserving cell geometry, typography, fill & hairlines."""
    r = item["rect"]
    x, y, w, h = float(r["x"]), float(r["y"]), float(r["w"]), float(r["h"])
    n_rows = int(item.get("nRows") or 0)
    n_cols = int(item.get("nCols") or 0)
    rows_data = item.get("rows") or []
    if n_rows < 2 or n_cols < 2 or not rows_data or w <= 2 or h <= 2:
        return None

    tbl_shape = slide.shapes.add_table(
        n_rows,
        n_cols,
        px_emu(x),
        px_emu(y),
        max(1, px_emu(w)),
        max(1, px_emu(h)),
    )
    tbl = tbl_shape.table

    # Disable default PowerPoint blue banding & theme table style so HTML fills/borders control appearance
    tbl_pr = tbl._tbl.find(qn("a:tblPr"))
    if tbl_pr is not None:
        for attr in ("bandRow", "bandCol", "firstRow", "lastRow", "firstCol", "lastCol"):
            tbl_pr.set(attr, "0")
        for sid in tbl_pr.findall(qn("a:tableStyleId")):
            tbl_pr.remove(sid)

    # Measure column widths from the first unmerged full-width row (fallback to even distribution)
    col_widths_px: list[float] = [w / n_cols] * n_cols
    for row_obj in rows_data:
        cells = row_obj.get("cells") or []
        if len(cells) == n_cols and all(int(c.get("colSpan", 1)) == 1 for c in cells):
            measured = [max(8.0, float((c.get("rect") or {}).get("w") or (w / n_cols))) for c in cells]
            tot = sum(measured) or w
            col_widths_px = [mw * (w / tot) for mw in measured]
            break

    for c_idx, cw in enumerate(col_widths_px):
        tbl.columns[c_idx].width = max(1, px_emu(cw))

    occupied: set[tuple[int, int]] = set()
    for r_idx, row_obj in enumerate(rows_data[:n_rows]):
        row_h = max(10.0, float(row_obj.get("heightPx") or (h / n_rows)))
        tbl.rows[r_idx].height = max(1, px_emu(row_h))
        c_cursor = 0
        for cell_data in row_obj.get("cells") or []:
            while (r_idx, c_cursor) in occupied and c_cursor < n_cols:
                c_cursor += 1
            if c_cursor >= n_cols:
                break
            c_span = max(1, min(int(cell_data.get("colSpan", 1)), n_cols - c_cursor))
            r_span = max(1, min(int(cell_data.get("rowSpan", 1)), n_rows - r_idx))
            for dr in range(r_span):
                for dc in range(c_span):
                    occupied.add((r_idx + dr, c_cursor + dc))

            cell = tbl.cell(r_idx, c_cursor)
            if c_span > 1 or r_span > 1:
                try:
                    cell.merge(tbl.cell(r_idx + r_span - 1, c_cursor + c_span - 1))
                except Exception:
                    pass

            eff_op = float(cell_data.get("opacity", 1.0))

            # Margins & vertical alignment
            cell.margin_top = px_emu(max(0.0, float(cell_data.get("padTop", 4.0)) * 0.6))
            cell.margin_bottom = px_emu(max(0.0, float(cell_data.get("padBottom", 4.0)) * 0.6))
            cell.margin_left = px_emu(max(0.0, float(cell_data.get("padLeft", 6.0)) * 0.7))
            cell.margin_right = px_emu(max(0.0, float(cell_data.get("padRight", 6.0)) * 0.7))
            va = str(cell_data.get("verticalAlign") or "middle")
            if va == "top":
                cell.vertical_anchor = MSO_ANCHOR.TOP
            elif va == "bottom":
                cell.vertical_anchor = MSO_ANCHOR.BOTTOM
            else:
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE

            # Per-side cell borders (explicit noFill on borderless sides)
            tc_pr = cell._tc.get_or_add_tcPr()
            cb = cell_data.get("borders") or {}
            for side_key, xml_tag in (("left", "a:lnL"), ("right", "a:lnR"), ("top", "a:lnT"), ("bottom", "a:lnB")):
                side_val = cb.get(side_key) or [0, "", "none"]
                bw_f = float(side_val[0] or 0.0)
                bcol = str(side_val[1] or "")
                bsty = str(side_val[2] or "solid").lower()
                _set_cell_border_xml(tc_pr, xml_tag, bw_f, bcol, bsty, eff_op)

            # DrawingML 要求单元格填充在边框元素之后。
            bg_alpha = float(cell_data.get("bgAlpha", 0.0))
            bg_parsed = parse_css_color(cell_data.get("backgroundColor"))
            if bg_parsed and bg_alpha > 0.01:
                cell.fill.solid()
                cell.fill.fore_color.rgb = bg_parsed[0]
                _attach_alpha(cell.fill._xPr, bg_alpha)
            else:
                cell.fill.background()

            # Cell text & run styling
            tf = cell.text_frame
            tf.word_wrap = True
            text_val = str(cell_data.get("text") or "")
            align_str = str(cell_data.get("textAlign") or "left")
            p_align = PP_ALIGN.RIGHT if align_str == "right" else (PP_ALIGN.CENTER if align_str == "center" else PP_ALIGN.LEFT)
            font_size = float(cell_data.get("fontSize") or 18.0)
            font_weight = int(cell_data.get("fontWeight") or (600 if cell_data.get("isHeader") else 400))
            latin_tf, ea_tf, is_bold = map_fonts(
                str(cell_data.get("fontFamily") or ""),
                font_weight,
                font_profile=font_profile,
            )
            color_parsed = parse_css_color(cell_data.get("color"))
            ls_px = float(cell_data.get("letterSpacingPx") or 0.0)

            lines = text_val.splitlines() or [""]
            for l_idx, line_txt in enumerate(lines):
                p = tf.paragraphs[0] if l_idx == 0 else tf.add_paragraph()
                p.alignment = p_align
                p.space_before = Pt(0)
                p.space_after = Pt(0)
                run = p.add_run()
                run.text = line_txt
                run.font.size = Pt(max(6.0, font_size * PT_PER_PX))
                run.font.bold = is_bold
                run.font.italic = str(cell_data.get("fontStyle") or "") in ("italic", "oblique")
                run.font.name = latin_tf
                _set_run_fonts(run, latin_tf, ea_tf, font_size_px=font_size)
                _set_run_letter_spacing_px(run, ls_px)
                if color_parsed:
                    run.font.color.rgb = color_parsed[0]
                    alpha_val = color_parsed[1] * eff_op
                    if alpha_val < 0.995:
                        r_pr = run._r.get_or_add_rPr()
                        sf = r_pr.find(qn("a:solidFill"))
                        if sf is not None:
                            _attach_alpha(sf, alpha_val)
            c_cursor += c_span

    return tbl_shape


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


def _image_has_transparency(img_path: Path) -> bool:
    try:
        with Image.open(img_path) as im:
            if im.mode in ("RGBA", "LA") or "transparency" in im.info:
                alpha = im.convert("RGBA").getchannel("A")
                lo, _ = alpha.getextrema()
                return lo < 252
            return False
    except Exception:
        return True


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


def _extract_single_bg_url(bg_image_css: str | None) -> str | None:
    """Return URL string if CSS background-image is a single url(...) without gradients/multiple layers."""
    if not bg_image_css:
        return None
    m = re.match(r"""^\s*url\(\s*(['"]?)([^'")]+)\1\s*\)\s*$""", bg_image_css.strip(), re.IGNORECASE)
    return m.group(2).strip() if m else None


_NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
_NS_P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"
_NS_P159 = "http://schemas.microsoft.com/office/powerpoint/2015/09/main"
_NS_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"

_MOTION_DEFAULTS: dict[str, dict[str, int]] = {
    "none": {"fade": 0, "push": 0, "push-up": 0, "wipe": 0, "zoom": 0, "prism": 0, "blinds": 0, "blinds-vert": 0, "blinds-horz": 0, "morph": 0, "enter": 0, "stagger": 0},
    "refined": {"fade": 340, "push": 420, "push-up": 420, "wipe": 420, "zoom": 480, "prism": 680, "blinds": 860, "blinds-vert": 860, "blinds-horz": 860, "morph": 900, "enter": 320, "stagger": 50},
    "cinematic": {"fade": 420, "push": 480, "push-up": 480, "wipe": 480, "zoom": 560, "prism": 760, "blinds": 900, "blinds-vert": 900, "blinds-horz": 900, "morph": 1020, "enter": 380, "stagger": 60},
}


def _insert_slide_motion_node(slide: Any, node: Any, slot: str) -> None:
    """Insert <p:transition>/<mc:AlternateContent> or <p:timing> in strict ECMA-376 <p:sld> order."""
    sld = slide._element
    tag_c_sld = f"{{{_NS_P}}}cSld"
    tag_clr_map = f"{{{_NS_P}}}clrMapOvr"
    tag_trans = f"{{{_NS_P}}}transition"
    tag_timing = f"{{{_NS_P}}}timing"
    tag_ext = f"{{{_NS_P}}}extLst"
    tag_mc_ac = f"{{{_NS_MC}}}AlternateContent"

    if slot == "transition":
        for ch in list(sld):
            if ch.tag == tag_trans:
                sld.remove(ch)
            elif ch.tag == tag_mc_ac and ch.find(f".//{{{_NS_P}}}transition") is not None:
                sld.remove(ch)
        insert_idx = 0
        for idx, ch in enumerate(list(sld)):
            if ch.tag in (tag_c_sld, tag_clr_map):
                insert_idx = idx + 1
        sld.insert(insert_idx, node)
    elif slot == "timing":
        for ch in list(sld):
            if ch.tag == tag_timing:
                sld.remove(ch)
        ext_el = sld.find(tag_ext)
        if ext_el is not None:
            sld.insert(list(sld).index(ext_el), node)
        else:
            sld.append(node)


def _apply_slide_transition(slide: Any, transition_kind: str, dur_ms: int, *, native_morph: bool = False) -> str:
    """Inject native OOXML <p:transition> (morph / prism / push / push-up / wipe / zoom / fade)."""
    kind = (transition_kind or "none").strip().lower()
    if kind == "none" or dur_ms <= 0:
        return "none"
    dur = int(dur_ms) if native_morph else max(150, min(2500, int(dur_ms)))
    spd = "slow" if native_morph or dur > 1050 else ("fast" if dur <= 500 else "med")

    if kind == "morph":
        fade_ms = min(dur, 950, max(540, round(dur * .78)))
        fade_spd = "slow" if native_morph else ("med" if fade_ms >= 500 else "fast")
        fallback = f'spd="{fade_spd}" p14:dur="{fade_ms}"'
        xml = (
            f'<mc:AlternateContent xmlns:mc="{_NS_MC}" xmlns:p="{_NS_P}" '
            f'xmlns:p14="{_NS_P14}">'
            f'<mc:Choice xmlns:p159="{_NS_P159}" Requires="p159">'
            f'<p:transition spd="{spd}" p14:dur="{dur}">'
            f'<p159:morph option="byObject"/>'
            f"</p:transition>"
            f"</mc:Choice>"
            f"<mc:Fallback>"
            f'<p:transition {fallback}><p:fade/></p:transition>'
            f"</mc:Fallback>"
            f"</mc:AlternateContent>"
        )
        _insert_slide_motion_node(slide, parse_xml(xml), "transition")
        return "morph"

    if kind == "prism":
        xml = (
            f'<mc:AlternateContent xmlns:mc="{_NS_MC}" xmlns:p="{_NS_P}" xmlns:p14="{_NS_P14}">'
            f'<mc:Choice Requires="p14">'
            f'<p:transition spd="{spd}" p14:dur="{dur}">'
            f'<p14:prism dir="l" isContent="1"/>'
            f"</p:transition>"
            f"</mc:Choice>"
            f"<mc:Fallback>"
            f'<p:transition spd="med" p14:dur="420"><p:push dir="l"/></p:transition>'
            f"</mc:Fallback>"
            f"</mc:AlternateContent>"
        )
        _insert_slide_motion_node(slide, parse_xml(xml), "transition")
        return "prism"

    if kind in ("push", "push-up"):
        direction = "u" if kind == "push-up" else "r"
        xml = (
            f'<p:transition xmlns:p="{_NS_P}" xmlns:p14="{_NS_P14}" '
            f'spd="{spd}" p14:dur="{dur}"><p:push dir="{direction}"/></p:transition>'
        )
        _insert_slide_motion_node(slide, parse_xml(xml), "transition")
        return kind

    if kind == "wipe":
        xml = (
            f'<p:transition xmlns:p="{_NS_P}" xmlns:p14="{_NS_P14}" '
            f'spd="{spd}" p14:dur="{dur}"><p:wipe dir="l"/></p:transition>'
        )
        _insert_slide_motion_node(slide, parse_xml(xml), "transition")
        return "wipe"

    if kind in ("blinds", "blinds-vert", "blinds-horz"):
        direction = "horz" if kind == "blinds-horz" else "vert"
        xml = (
            f'<p:transition xmlns:p="{_NS_P}" xmlns:p14="{_NS_P14}" '
            f'spd="{spd}" p14:dur="{dur}"><p:blinds dir="{direction}"/></p:transition>'
        )
        _insert_slide_motion_node(slide, parse_xml(xml), "transition")
        return "blinds"

    if kind == "zoom":
        xml = (
            f'<p:transition xmlns:p="{_NS_P}" xmlns:p14="{_NS_P14}" '
            f'spd="{spd}" p14:dur="{dur}"><p:zoom dir="in"/></p:transition>'
        )
        _insert_slide_motion_node(slide, parse_xml(xml), "transition")
        return "zoom"

    xml = (
        f'<p:transition xmlns:p="{_NS_P}" xmlns:p14="{_NS_P14}" '
        f'spd="{spd}" p14:dur="{dur}"><p:fade/></p:transition>'
    )
    _insert_slide_motion_node(slide, parse_xml(xml), "transition")
    return "fade"


def _build_entrance_effect_xml(
    spid: int,
    anim_kind: str,
    node_type: str,
    delay_ms: int,
    dur_ms: int,
    next_id: Any,
    *,
    native_morph: bool = False,
    anim_offset: float | None = None,
) -> str:
    """Build a valid OOXML <p:par> entrance node for a single shape spid."""
    kind = (anim_kind or "float-up").strip().lower()
    dur = max(120, min(2400, int(dur_ms)))
    delay = max(0, int(delay_ms))

    preset_map = {
        "fade": ("10", "0"),
        "cinema-fade": ("10", "0"),
        "float-up": ("42", "0"),
        "float-left": ("42", "0"),
        "wipe": ("22", "8"),
        "wipe-right": ("22", "8"),
        "wipe-up": ("22", "4"),
        "blinds-h": ("3", "10"),
        "blinds-v": ("3", "5"),
        "barn-h": ("16", "10"),
        "barn-v": ("16", "5"),
        "scale-in": ("23", "16"),
    }
    preset_id, preset_sub = preset_map.get(kind, ("42", "0"))

    id_outer = next_id()
    id_set = next_id()
    id_fx = next_id()

    set_xml = (
        f"<p:set>"
        f'<p:cBhvr><p:cTn id="{id_set}" dur="1" fill="hold">'
        f'<p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>'
        f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>'
        f"<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>"
        f"</p:cBhvr>"
        f'<p:to><p:strVal val="visible"/></p:to>'
        f"</p:set>"
    )

    if kind in ("wipe", "wipe-right", "wipe-up", "blinds-h", "blinds-v", "barn-h", "barn-v"):
        filter_map = {
            "wipe": "wipe(left)",
            "wipe-right": "wipe(right)",
            "wipe-up": "wipe(up)",
            "blinds-h": "blinds(horizontal)",
            "blinds-v": "blinds(vertical)",
            "barn-h": "barn(outVertical)",
            "barn-v": "barn(outHorizontal)",
        }
        fx_xml = (
            f'<p:animEffect transition="in" filter="{filter_map[kind]}">'
            f'<p:cBhvr><p:cTn id="{id_fx}" dur="{dur}"/>'
            f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr>'
            f"</p:animEffect>"
        )
        extra_xml = ""
    else:
        fx_xml = (
            f'<p:animEffect transition="in" filter="fade">'
            f'<p:cBhvr><p:cTn id="{id_fx}" dur="{dur}"/>'
            f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr>'
            f"</p:animEffect>"
        )
        extra_xml = ""
        if kind == "float-up":
            default_off = 0.03 if native_morph else 0.024
            offset = f"{anim_offset:.4f}".rstrip("0").rstrip(".") if anim_offset is not None else str(default_off)
            decel = "100000" if (native_morph or anim_offset is not None) else "80000"
            if native_morph:
                extra_xml = (
                    f'<p:anim calcmode="lin" valueType="num">'
                    f'<p:cBhvr><p:cTn id="{next_id()}" dur="{dur}" fill="hold"/>'
                    f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>'
                    f'<p:attrNameLst><p:attrName>ppt_x</p:attrName></p:attrNameLst></p:cBhvr>'
                    f'<p:tavLst><p:tav tm="0"><p:val><p:strVal val="#ppt_x"/></p:val></p:tav>'
                    f'<p:tav tm="100000"><p:val><p:strVal val="#ppt_x"/></p:val></p:tav></p:tavLst></p:anim>'
                )
            id_move = next_id()
            extra_xml += (
                f'<p:anim calcmode="lin" valueType="num">'
                f'<p:cBhvr><p:cTn id="{id_move}" dur="{dur}" decel="{decel}" fill="hold"/>'
                f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>'
                f"<p:attrNameLst><p:attrName>ppt_y</p:attrName></p:attrNameLst>"
                f"</p:cBhvr>"
                f"<p:tavLst>"
                f'<p:tav tm="0"><p:val><p:strVal val="#ppt_y+{offset}"/></p:val></p:tav>'
                f'<p:tav tm="100000"><p:val><p:strVal val="#ppt_y"/></p:val></p:tav>'
                f"</p:tavLst>"
                f"</p:anim>"
            )
        elif kind == "float-left":
            offset = f"{anim_offset:.4f}".rstrip("0").rstrip(".") if anim_offset is not None else "0.020"
            id_move = next_id()
            extra_xml = (
                f'<p:anim calcmode="lin" valueType="num">'
                f'<p:cBhvr><p:cTn id="{id_move}" dur="{dur}" decel="85000" fill="hold"/>'
                f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>'
                f"<p:attrNameLst><p:attrName>ppt_x</p:attrName></p:attrNameLst>"
                f"</p:cBhvr>"
                f"<p:tavLst>"
                f'<p:tav tm="0"><p:val><p:strVal val="#ppt_x+{offset}"/></p:val></p:tav>'
                f'<p:tav tm="100000"><p:val><p:strVal val="#ppt_x"/></p:val></p:tav>'
                f"</p:tavLst>"
                f"</p:anim>"
            )
        elif kind == "scale-in":
            id_scale = next_id()
            extra_xml = (
                f"<p:animScale>"
                f'<p:cBhvr><p:cTn id="{id_scale}" dur="{dur}" decel="85000" fill="hold"/>'
                f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>'
                f"</p:cBhvr>"
                f'<p:from x="95000" y="95000"/><p:to x="100000" y="100000"/>'
                f"</p:animScale>"
            )

    return (
        f"<p:par>"
        f'<p:cTn id="{id_outer}" presetID="{preset_id}" presetClass="entr" presetSubtype="{preset_sub}" '
        f'fill="hold" grpId="0" nodeType="{node_type}">'
        f'<p:stCondLst><p:cond delay="{delay}"/></p:stCondLst>'
        f"<p:childTnLst>{set_xml}{fx_xml}{extra_xml}</p:childTnLst>"
        f"</p:cTn>"
        f"</p:par>"
    )


def _apply_slide_timing(
    slide: Any, anim_entries: list[dict[str, Any]], preset_cfg: dict[str, int], *,
    native_morph: bool = False, fade_out_spid: int | None = None,
) -> int:
    """Inject native OOXML <p:timing> for auto-staggered and optional click-step entrance builds."""
    if preset_cfg.get("enter", 0) <= 0:
        return 0

    dedup: list[dict[str, Any]] = []
    seen_spids: set[int] = set()
    for ent in anim_entries:
        spid = int(ent["spid"])
        if spid in seen_spids:
            continue
        seen_spids.add(spid)
        dedup.append(ent)
    if not dedup and fade_out_spid is None:
        return 0

    auto_items = [e for e in dedup if e.get("trigger") != "click"]
    click_items = [e for e in dedup if e.get("trigger") == "click"]

    id_box = [2]  # id=1 tmRoot, id=2 mainSeq

    def _next_id() -> int:
        id_box[0] += 1
        return id_box[0]

    seq_groups_xml: list[str] = []
    default_dur = preset_cfg["enter"]
    stagger_ms = preset_cfg["stagger"]

    if auto_items or fade_out_spid is not None:
        auto_sorted = sorted(auto_items, key=lambda e: (int(e.get("order") or 1), int(e.get("seq") or 0)))
        id_grp_outer = _next_id()
        id_grp_inner = _next_id()
        children_xml: list[str] = []
        for idx, ent in enumerate(auto_sorted):
            ord_num = max(1, int(ent.get("order") or 1))
            delay_val = ent.get("delay_ms")
            delay = int(delay_val) if delay_val is not None else (ord_num - 1) * stagger_ms
            dur_val = ent.get("dur_ms")
            dur = int(dur_val) if dur_val is not None else default_dur
            children_xml.append(
                _build_entrance_effect_xml(
                    spid=int(ent["spid"]),
                    anim_kind=str(ent.get("anim") or "float-up"),
                    node_type="withEffect",
                    delay_ms=delay,
                    dur_ms=dur,
                    next_id=_next_id,
                    native_morph=native_morph,
                    anim_offset=ent.get("offset"),
                )
            )
        if fade_out_spid is not None:
            children_xml.append(
                f'<p:par><p:cTn id="{_next_id()}" presetID="10" presetClass="exit" '
                f'presetSubtype="0" fill="hold" grpId="0" nodeType="withEffect">'
                f'<p:stCondLst><p:cond delay="600"/></p:stCondLst><p:childTnLst>'
                f'<p:animEffect transition="out" filter="fade"><p:cBhvr>'
                f'<p:cTn id="{_next_id()}" dur="600" fill="hold"/>'
                f'<p:tgtEl><p:spTgt spid="{fade_out_spid}"/></p:tgtEl>'
                f'</p:cBhvr></p:animEffect></p:childTnLst></p:cTn></p:par>'
            )
        seq_groups_xml.append(
            f"<p:par>"
            f'<p:cTn id="{id_grp_outer}" fill="hold">'
            f'<p:stCondLst><p:cond delay="indefinite"/><p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond></p:stCondLst>'
            f"<p:childTnLst><p:par>"
            f'<p:cTn id="{id_grp_inner}" fill="hold">'
            f'<p:stCondLst><p:cond delay="0"/></p:stCondLst>'
            f"<p:childTnLst>{''.join(children_xml)}</p:childTnLst>"
            f"</p:cTn></p:par></p:childTnLst>"
            f"</p:cTn></p:par>"
        )

    if click_items:
        by_order: dict[int, list[dict[str, Any]]] = {}
        for idx, ent in enumerate(click_items):
            ord_key = int(ent.get("order") or (idx + 1))
            by_order.setdefault(ord_key, []).append(ent)
        for ord_key in sorted(by_order.keys()):
            grp = by_order[ord_key]
            id_grp_outer = _next_id()
            id_grp_inner = _next_id()
            children_xml = []
            for idx, ent in enumerate(grp):
                nt = "clickEffect" if idx == 0 else "withEffect"
                delay_val = ent.get("delay_ms")
                delay = int(delay_val) if delay_val is not None else min(idx * 25, 180)
                dur_val = ent.get("dur_ms")
                dur = int(dur_val) if dur_val is not None else default_dur
                children_xml.append(
                    _build_entrance_effect_xml(
                        spid=int(ent["spid"]),
                        anim_kind=str(ent.get("anim") or "float-up"),
                        node_type=nt,
                        delay_ms=delay,
                        dur_ms=dur,
                        next_id=_next_id,
                        native_morph=native_morph,
                        anim_offset=ent.get("offset"),
                    )
                )
            seq_groups_xml.append(
                f"<p:par>"
                f'<p:cTn id="{id_grp_outer}" fill="hold">'
                f'<p:stCondLst><p:cond delay="indefinite"/></p:stCondLst>'
                f"<p:childTnLst><p:par>"
                f'<p:cTn id="{id_grp_inner}" fill="hold">'
                f'<p:stCondLst><p:cond delay="0"/></p:stCondLst>'
                f"<p:childTnLst>{''.join(children_xml)}</p:childTnLst>"
                f"</p:cTn></p:par></p:childTnLst>"
                f"</p:cTn></p:par>"
            )

    # Per MS-OI29500, <p:bldP spid="..."/> may ONLY target text-bearing <p:sp> shapes (never <p:pic>)
    text_sp_ids: set[int] = set()
    sp_tree = slide._element.find(f".//{{{_NS_P}}}cSld/{{{_NS_P}}}spTree")
    if sp_tree is not None:
        for sp_el in sp_tree.findall(f".//{{{_NS_P}}}sp"):
            text_body = sp_el.find(f"{{{_NS_P}}}txBody")
            if text_body is None or (native_morph and not any(
                (text.text or "").strip() for text in text_body.iter(qn("a:t"))
            )):
                continue
            c_nv_pr = sp_el.find(f"{{{_NS_P}}}nvSpPr/{{{_NS_P}}}cNvPr")
            if c_nv_pr is not None and (c_nv_pr.get("id") or "").isdigit():
                text_sp_ids.add(int(c_nv_pr.get("id")))

    bld_spids = [int(e["spid"]) for e in dedup if int(e["spid"]) in text_sp_ids]
    anim_bg = ' animBg="1"' if native_morph else ""
    bld_lst_xml = (
        f"<p:bldLst>{''.join(f'<p:bldP spid=\"{sid}\" grpId=\"0\"{anim_bg}/>' for sid in bld_spids)}</p:bldLst>"
        if bld_spids
        else ""
    )
    timing_xml = (
        f'<p:timing xmlns:p="{_NS_P}">'
        f"<p:tnLst><p:par>"
        f'<p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot">'
        f"<p:childTnLst>"
        f'<p:seq concurrent="1" nextAc="seek">'
        f'<p:cTn id="2" dur="indefinite" nodeType="mainSeq">'
        f"<p:childTnLst>{''.join(seq_groups_xml)}</p:childTnLst>"
        f"</p:cTn>"
        f'<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>'
        f'<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst>'
        f"</p:seq>"
        f"</p:childTnLst>"
        f"</p:cTn>"
        f"</p:par></p:tnLst>"
        f"{bld_lst_xml}"
        f"</p:timing>"
    )
    _insert_slide_motion_node(slide, parse_xml(timing_xml), "timing")
    return len(dedup)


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
    # 非全幅小槽图自动按 1.5x 上限安全收敛像素，全幅底图保持原分辨率
    max_px = None if (eff_w >= 1760 and eff_h >= 980) else (max(240, round(eff_w * 1.5)), max(240, round(eff_h * 1.5)))
    safe_path = _ensure_pptx_safe_image(eff_path, tmp_dir, max_px=max_px)
    photo = slide.shapes.add_picture(
        str(safe_path), px_emu(eff_x), px_emu(eff_y), width=max(1, px_emu(eff_w)), height=max(1, px_emu(eff_h))
    )
    if alt is not None:
        photo._element.nvPicPr.cNvPr.set("descr", alt)
    return photo


def _parse_item_borders(
    item: dict[str, Any],
) -> tuple[dict[str, tuple[float, RGBColor, float, str]], bool]:
    eff_op = float(item.get("opacity", 1.0))
    borders = item.get("borders") or {}
    border_styles = item.get("borderStyles") or {}
    parsed_edges: dict[str, tuple[float, RGBColor, float, str]] = {}
    for side in ("top", "right", "bottom", "left"):
        bw, bcol = borders.get(side, [0, ""])
        bstyle = str(border_styles.get(side) or "solid").lower()
        bw_f = float(bw or 0.0)
        if bw_f > 0.1:
            bp = parse_css_color(bcol)
            if bp and bp[1] * eff_op > 0.01:
                parsed_edges[side] = (bw_f, bp[0], bp[1] * eff_op, bstyle)
    uniform = False
    if len(parsed_edges) == 4:
        vals = list(parsed_edges.values())
        w0, c0, a0, s0 = vals[0]
        if all(
            abs(vw - w0) < 0.2 and vc == c0 and abs(va - a0) < 0.02 and vs == s0
            for vw, vc, va, vs in vals[1:]
        ):
            uniform = True
    return parsed_edges, uniform


def _apply_optional_crop_mask(pic: Any, item: dict[str, Any]) -> None:
    mask = str(item.get("cropMask") or "").strip().lower()
    if not mask or pic is None:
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


def audit_pptx_timing_xml(pptx_path: Path) -> list[str]:
    """Audit slide OOXML <p:timing> trees for PowerPoint entrance-animation defects."""
    if not Path(pptx_path).is_file():
        return [f"Missing PPTX file: {pptx_path}"]
    prs = Presentation(str(pptx_path))
    issues: list[str] = []
    for idx, slide in enumerate(prs.slides, start=1):
        sld_el = slide._element

        # Collect slide shapes (spid -> local tag) and text-bearing <p:sp> IDs
        all_shape_tags: dict[int, str] = {}
        text_sp_ids: set[int] = set()
        sp_tree = sld_el.find(f".//{{{_NS_P}}}cSld/{{{_NS_P}}}spTree")
        if sp_tree is not None:
            for el in sp_tree.iter():
                tag = el.tag
                if not isinstance(tag, str) or not tag.startswith(f"{{{_NS_P}}}"):
                    continue
                local = tag.split("}", 1)[1]
                nv_tag = {
                    "sp": "nvSpPr",
                    "pic": "nvPicPr",
                    "graphicFrame": "nvGraphicFramePr",
                    "cxnSp": "nvCxnSpPr",
                    "grpSp": "nvGrpSpPr",
                }.get(local)
                if not nv_tag:
                    continue
                c_nv_pr = el.find(f"{{{_NS_P}}}{nv_tag}/{{{_NS_P}}}cNvPr")
                if c_nv_pr is None:
                    continue
                sid_raw = (c_nv_pr.get("id") or "").strip()
                if not sid_raw.isdigit():
                    continue
                sid = int(sid_raw)
                all_shape_tags[sid] = local
                if local == "sp" and el.find(f"{{{_NS_P}}}txBody") is not None:
                    text_sp_ids.add(sid)

        # 1. Every <p:set> targeting style.visibility must have <p:to><p:strVal val="visible|hidden"/>
        for set_el in sld_el.findall(f".//{{{_NS_P}}}set"):
            attrs = [
                (a.text or "").strip()
                for a in set_el.findall(f".//{{{_NS_P}}}attrName")
                if (a.text or "").strip()
            ]
            if "style.visibility" in attrs:
                str_vals = set_el.findall(f"{{{_NS_P}}}to/{{{_NS_P}}}strVal")
                if not str_vals:
                    issues.append(
                        f"Slide {idx}: <p:set> targeting style.visibility is missing <p:to><p:strVal>"
                    )
                else:
                    for sv in str_vals:
                        val = (sv.get("val") or "").strip()
                        if val not in ("visible", "hidden"):
                            issues.append(
                                f"Slide {idx}: invalid <p:set> style.visibility value {val!r} (must be 'visible' or 'hidden')"
                            )

        # 2. Validate cTn/@id references and direct <p:par> triggers under mainSeq
        for timing_el in sld_el.findall(f".//{{{_NS_P}}}timing"):
            valid_ctn_ids = {
                c.get("id")
                for c in timing_el.findall(f".//{{{_NS_P}}}cTn")
                if c.get("id")
            }
            for tn_el in timing_el.findall(f".//{{{_NS_P}}}tn"):
                ref_id = (tn_el.get("val") or "").strip()
                if not ref_id or ref_id not in valid_ctn_ids:
                    issues.append(
                        f"Slide {idx}: <p:timing> <p:tn val={ref_id!r}/> references nonexistent cTn id"
                    )

            for ctn in timing_el.findall(f".//{{{_NS_P}}}cTn[@nodeType='mainSeq']"):
                child_lst = ctn.find(f"{{{_NS_P}}}childTnLst")
                if child_lst is None:
                    continue
                for par in child_lst.findall(f"{{{_NS_P}}}par"):
                    par_ctn = par.find(f"{{{_NS_P}}}cTn")
                    if par_ctn is None:
                        continue
                    st_lst = par_ctn.find(f"{{{_NS_P}}}stCondLst")
                    conds = st_lst.findall(f"{{{_NS_P}}}cond") if st_lst is not None else []
                    if conds and all(
                        c.get("delay") == "0" and not c.get("evt") and len(c) == 0
                        for c in conds
                    ):
                        issues.append(
                            f'Slide {idx}: mainSeq child <p:par> has bare <p:cond delay="0"/> without delay="indefinite" or event trigger'
                        )
                    has_indef = any(c.get("delay") == "indefinite" for c in conds)
                    if has_indef:
                        desc_node_types = {
                            (c.get("nodeType") or "").strip()
                            for c in par.findall(f".//{{{_NS_P}}}cTn")
                        }
                        has_click = "clickEffect" in desc_node_types
                        has_non_click = bool(desc_node_types & {"withEffect", "afterEffect"})
                        if has_non_click and not has_click:
                            has_evt_tn = any(
                                bool((c.get("evt") or "").strip())
                                and any(
                                    (t.get("val") or "").strip() in valid_ctn_ids
                                    for t in c.findall(f"{{{_NS_P}}}tn")
                                )
                                for c in conds
                            )
                            if not has_evt_tn:
                                issues.append(
                                    f'Slide {idx}: mainSeq auto-entrance <p:par> has delay="indefinite" without a valid sibling event <p:cond evt="..."><p:tn val="..."/></p:cond>'
                                )

        # 3. Zero <p:anim> nodes using #ppt_x or #ppt_y with additive="sum" (which doubles coordinates)
        for anim_el in sld_el.findall(f".//{{{_NS_P}}}anim"):
            cbhvr = anim_el.find(f"{{{_NS_P}}}cBhvr")
            if cbhvr is None or (cbhvr.get("additive") or "").strip().lower() != "sum":
                continue
            str_vals = [(sv.get("val") or "") for sv in anim_el.findall(f".//{{{_NS_P}}}strVal")]
            if any("#ppt_x" in v or "#ppt_y" in v for v in str_vals):
                issues.append(
                    f'Slide {idx}: <p:anim> with #ppt_x/#ppt_y formula must not use additive="sum"'
                )

        # 4. Every <p:bldP spid="..."/> must target an existing text-bearing <p:sp> (never <p:pic>)
        for bld_el in sld_el.findall(f".//{{{_NS_P}}}bldLst/{{{_NS_P}}}bldP"):
            sid_raw = (bld_el.get("spid") or "").strip()
            if not sid_raw.isdigit():
                issues.append(f"Slide {idx}: <p:bldP> has invalid spid {sid_raw!r}")
                continue
            sid = int(sid_raw)
            if sid not in all_shape_tags:
                issues.append(f"Slide {idx}: <p:bldP spid=\"{sid}\"/> references nonexistent shape")
            elif sid not in text_sp_ids:
                issues.append(
                    f"Slide {idx}: <p:bldP spid=\"{sid}\"/> targets non-text-bearing <p:{all_shape_tags[sid]}> instead of text-bearing <p:sp>"
                )

    return issues


def audit_compiled_pptx(
    pptx_path: Path,
    expected_slides: int | None = None,
    expected_w_emu: int | None = None,
    expected_h_emu: int | None = None,
) -> dict[str, Any]:
    if not pptx_path.is_file():
        return {"ok": False, "issues": [f"Missing PPTX file: {pptx_path}"]}
    prs = Presentation(str(pptx_path))
    issues: list[str] = []

    if expected_w_emu is not None and expected_h_emu is not None:
        if prs.slide_width != expected_w_emu or prs.slide_height != expected_h_emu:
            issues.append(
                f"Unexpected EMU dimensions: {prs.slide_width}x{prs.slide_height} (expected {expected_w_emu}x{expected_h_emu})"
            )
    else:
        valid_emus = {
            (round(w * EMU_PER_PX), round(h * EMU_PER_PX))
            for w, h in ((1920, 1080), (1080, 1440), (1080, 1920), (1440, 1440), (int(CANVAS_W_PX), int(CANVAS_H_PX)))
        } | {(int(SLIDE_W_EMU), int(SLIDE_H_EMU))}
        if (int(prs.slide_width), int(prs.slide_height)) not in valid_emus:
            issues.append(
                f"Unexpected EMU dimensions: {prs.slide_width}x{prs.slide_height} (expected {SLIDE_W_EMU}x{SLIDE_H_EMU})"
            )
    if expected_slides is not None and len(prs.slides) != expected_slides:
        issues.append(f"Slide count mismatch: expected {expected_slides}, got {len(prs.slides)}")
    if not prs.slides:
        issues.append("PPTX has 0 slides")

    slides_info: list[dict[str, Any]] = []
    for idx, slide in enumerate(prs.slides, start=1):
        shapes_count = len(slide.shapes)
        text_boxes_count = 0
        pictures_count = 0
        auto_shapes_count = 0
        tables_count = 0
        table_text_cells = 0
        fonts: set[str] = set()
        samples: list[str] = []

        for shape in slide.shapes:
            if shape.has_table:
                tables_count += 1
                for row in shape.table.rows:
                    for cell in row.cells:
                        ctxt = cell.text_frame.text.strip()
                        if ctxt:
                            table_text_cells += 1
                            if len(samples) < 6:
                                samples.append(ctxt.replace("\n", " / ")[:60])
                        for para in cell.text_frame.paragraphs:
                            for run in para.runs:
                                if run.font and run.font.name:
                                    fonts.add(run.font.name)
            elif shape.has_text_frame:
                txt = shape.text_frame.text.strip()
                if txt:
                    text_boxes_count += 1
                    if len(samples) < 6:
                        samples.append(txt.replace("\n", " / ")[:60])
                for para in shape.text_frame.paragraphs:
                    for run in para.runs:
                        if run.font and run.font.name:
                            fonts.add(run.font.name)
                        r_pr = run._r.find(qn("a:rPr"))
                        if r_pr is not None:
                            ea_el = r_pr.find(qn("a:ea"))
                            if ea_el is not None and ea_el.get("typeface"):
                                fonts.add(str(ea_el.get("typeface")))
            if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                pictures_count += 1
            elif shape.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE:
                auto_shapes_count += 1

        if (text_boxes_count + table_text_cells) < 1:
            issues.append(f"Slide {idx}: only {text_boxes_count} editable text boxes and {table_text_cells} table cells (expected >= 1)")

        sld_el = slide._element
        morph_el = sld_el.find(f".//{{{_NS_P159}}}morph")
        trans_el = sld_el.find(f".//{{{_NS_P}}}transition")
        if morph_el is not None:
            slide_trans_name = "morph"
        elif trans_el is not None:
            if trans_el.find(f"{{{_NS_P}}}push") is not None:
                slide_trans_name = "push"
            elif trans_el.find(f"{{{_NS_P}}}fade") is not None:
                slide_trans_name = "fade"
            else:
                slide_trans_name = "other"
        else:
            slide_trans_name = "none"
        morph_shapes_count = sum(1 for sh in slide.shapes if str(getattr(sh, "name", "") or "").startswith("!!"))
        animated_spids = {
            el.get("spid")
            for el in sld_el.findall(f".//{{{_NS_P}}}timing//{{{_NS_P}}}spTgt")
            if el.get("spid")
        }

        slides_info.append(
            {
                "slide": idx,
                "shapes_count": shapes_count,
                "text_boxes_count": text_boxes_count,
                "auto_shapes_count": auto_shapes_count,
                "pictures_count": pictures_count,
                "tables_count": tables_count,
                "transition": slide_trans_name,
                "has_morph": morph_el is not None,
                "morph_shapes_count": morph_shapes_count,
                "animated_shapes_count": len(animated_spids),
                "fonts": sorted(fonts),
                "sample_texts": samples,
            }
        )

    issues.extend(audit_pptx_timing_xml(pptx_path))

    return {
        "ok": len(issues) == 0,
        "pptx_path": str(pptx_path),
        "emu_dimensions": [int(prs.slide_width), int(prs.slide_height)],
        "dimensions_in": [round(prs.slide_width.inches, 4), round(prs.slide_height.inches, 4)],
        "slide_count": len(prs.slides),
        "issues": issues,
        "slides": slides_info,
    }


def _is_finite_num(val: Any) -> bool:
    if isinstance(val, bool) or not isinstance(val, (int, float)):
        return False
    try:
        return math.isfinite(float(val))
    except (TypeError, ValueError, OverflowError):
        return False


def extract_slide_capture_requests(
    slide_data: dict[str, Any],
    canvas_w: float = CANVAS_W_PX,
    canvas_h: float = CANVAS_H_PX,
) -> list[dict[str, Any]]:
    explicit = slide_data.get("captureRequests")
    if isinstance(explicit, list):
        return [r for r in explicit if isinstance(r, dict) and r.get("captureId")]

    slide_idx = int(slide_data.get("slideIdx") or 1)
    requests_out: list[dict[str, Any]] = []
    if slide_data.get("hasBackgroundImage") and not _extract_single_bg_url(slide_data.get("backgroundImageCss")):
        requests_out.append(
            {
                "captureId": f"s{slide_idx}-bg",
                "kind": "slide_bg",
                "slideIdx": slide_idx,
                "hideChildren": True,
            }
        )

    fg_count = 0
    has_bg_pic = bool(slide_data.get("hasBackgroundImage"))
    for item in slide_data.get("items") or []:
        if not isinstance(item, dict):
            continue
        kind = item.get("kind")
        cid = item.get("captureId")
        if kind == "transformed_visual" and cid:
            req_entry: dict[str, Any] = {
                "captureId": str(cid),
                "kind": "transformed_visual",
                "slideIdx": slide_idx,
                "rect": item.get("rect"),
                "hideChildren": bool(item.get("hideChildren")),
            }
            if item.get("captureClip"):
                req_entry["captureClip"] = True
            requests_out.append(req_entry)
            fg_count += 1
        elif kind == "gradient_box" and cid:
            requests_out.append(
                {
                    "captureId": str(cid),
                    "kind": "gradient_box",
                    "slideIdx": slide_idx,
                    "rect": item.get("rect"),
                    "hideChildren": bool(item.get("hasChildren")),
                }
            )
            fg_count += 1
        elif kind == "svg" and cid:
            requests_out.append(
                {
                    "captureId": str(cid),
                    "kind": "svg",
                    "slideIdx": slide_idx,
                    "rect": item.get("rect"),
                    "hideChildren": False,
                }
            )
            fg_count += 1
        elif kind == "img":
            r = item.get("rect") or {}
            x = float(r.get("x", 0.0))
            y = float(r.get("y", 0.0))
            w = float(r.get("w", 0.0))
            h = float(r.get("h", 0.0))
            is_full_bleed_bottom = (
                fg_count == 0
                and x <= 2.0
                and y <= 2.0
                and w >= canvas_w - 4.0
                and h >= canvas_h - 4.0
                and not (item.get("motion") or {}).get("morphId")
            )
            if is_full_bleed_bottom:
                img_opacity = float(item.get("opacity", 1.0))
                if (item.get("needsCapture") or img_opacity < 0.99 or has_bg_pic) and cid:
                    requests_out.append(
                        {
                            "captureId": str(cid),
                            "kind": "slide_bg_with_bottom_img" if has_bg_pic else "img",
                            "slideIdx": slide_idx,
                            "rect": r,
                            "hideChildren": False,
                        }
                    )
                has_bg_pic = True
            else:
                if item.get("needsCapture") and cid:
                    requests_out.append(
                        {
                            "captureId": str(cid),
                            "kind": "img",
                            "slideIdx": slide_idx,
                            "rect": r,
                            "hideChildren": False,
                        }
                    )
                fg_count += 1
        else:
            fg_count += 1
    return requests_out


def validate_slide_manifest(
    manifest: Any,
    *,
    check_sanity: bool = False,
) -> dict[str, Any]:
    if not isinstance(manifest, dict):
        raise ValueError("Slide manifest must be a JSON object")

    ver = manifest.get("manifest_version")
    if isinstance(ver, bool) or not isinstance(ver, int) or ver != MANIFEST_VERSION:
        raise ValueError(
            f"Unsupported or missing manifest_version: {ver!r} (expected {MANIFEST_VERSION})"
        )

    canvas = manifest.get("canvas")
    if not isinstance(canvas, dict):
        raise ValueError("Manifest 'canvas' must be an object with 'width' and 'height'")
    raw_w = canvas.get("width")
    raw_h = canvas.get("height")
    if not _is_finite_num(raw_w) or not _is_finite_num(raw_h):
        raise ValueError("Manifest canvas width and height must be finite numbers")
    canvas_w = int(round(float(raw_w)))
    canvas_h = int(round(float(raw_h)))
    if canvas_w < 64 or canvas_w > 10000 or canvas_h < 64 or canvas_h > 10000:
        raise ValueError(f"Manifest canvas dimensions out of valid range: {canvas_w}x{canvas_h}")

    slides = manifest.get("slides")
    if not isinstance(slides, list) or len(slides) == 0:
        raise ValueError("Manifest 'slides' must be a non-empty list")
    if len(slides) > 200:
        raise ValueError(f"Manifest 'slides' exceeds maximum slide count (200): {len(slides)}")

    for idx, slide in enumerate(slides, start=1):
        if not isinstance(slide, dict):
            raise ValueError(f"Slide #{idx} in manifest must be an object")
        items = slide.get("items")
        if not isinstance(items, list):
            raise ValueError(f"Slide #{idx} 'items' must be a list")
        cap_reqs = slide.get("captureRequests")
        if cap_reqs is not None and not isinstance(cap_reqs, list):
            raise ValueError(f"Slide #{idx} 'captureRequests' must be a list when present")

        text_item_count = 0
        for item_idx, item in enumerate(items):
            if not isinstance(item, dict):
                raise ValueError(f"Slide #{idx} item #{item_idx} must be an object")
            kind = item.get("kind")
            if not isinstance(kind, str) or kind not in _VALID_MANIFEST_ITEM_KINDS:
                raise ValueError(f"Slide #{idx} item #{item_idx} has invalid kind: {kind!r}")

            if kind == "text":
                if "blockWidth" in item and item["blockWidth"] is not None:
                    bw = item["blockWidth"]
                    if not _is_finite_num(bw) or float(bw) <= 0:
                        raise ValueError(
                            f"Slide #{idx} text item #{item_idx} has invalid 'blockWidth': {bw!r} (expected finite number > 0)"
                        )
                if "direction" in item and item["direction"] is not None:
                    direction = item["direction"]
                    if not isinstance(direction, str) or direction not in ("ltr", "rtl"):
                        raise ValueError(
                            f"Slide #{idx} text item #{item_idx} has invalid 'direction': {direction!r} (expected 'ltr' or 'rtl')"
                        )
                lines = item.get("lines")
                if not isinstance(lines, list) or len(lines) == 0:
                    raise ValueError(f"Slide #{idx} text item #{item_idx} must have non-empty 'lines'")
                for ln in lines:
                    if not isinstance(ln, dict):
                        raise ValueError(f"Slide #{idx} text line must be an object")
                    if "joinFromPrev" in ln and ln["joinFromPrev"] is not None:
                        jfp = ln["joinFromPrev"]
                        if not isinstance(jfp, str) or jfp not in ("hard", "space", "direct"):
                            raise ValueError(
                                f"Slide #{idx} text line has invalid 'joinFromPrev': {jfp!r} (expected 'hard', 'space', or 'direct')"
                            )
                    for coord in ("x", "y", "w", "h"):
                        if not _is_finite_num(ln.get(coord)):
                            raise ValueError(f"Slide #{idx} text line missing finite '{coord}'")
                    lx, ly, lw, lh = float(ln["x"]), float(ln["y"]), float(ln["w"]), float(ln["h"])
                    if lw <= 0 or lh <= 0:
                        raise ValueError(f"Slide #{idx} text line has non-positive size: {lw}x{lh}")
                    if check_sanity and (
                        lx + lw <= 0
                        or lx >= canvas_w
                        or ly + lh <= 0
                        or ly >= canvas_h
                        or lx < -canvas_w * 0.5
                        or ly < -canvas_h * 0.5
                        or lx + lw > canvas_w * 1.5
                        or ly + lh > canvas_h * 1.5
                    ):
                        raise ValueError(
                            f"Sanity check failed on slide #{idx}: text line box ({lx},{ly},{lw},{lh}) outside canvas {canvas_w}x{canvas_h}"
                        )
                    runs = ln.get("runs")
                    if not isinstance(runs, list) or len(runs) == 0:
                        raise ValueError(f"Slide #{idx} text line must have non-empty 'runs'")
                    for r_i, r in enumerate(runs):
                        if not isinstance(r, dict):
                            raise ValueError(f"Slide #{idx} text line run #{r_i} must be an object")
                        if "href" in r and r["href"] is not None and not isinstance(r["href"], str):
                            raise ValueError(f"Slide #{idx} text line run #{r_i} 'href' must be a string")
                    if any(str(r.get("text") or "").strip() for r in runs):
                        text_item_count += 1
            else:
                if kind == "img" and "cropMask" in item and item["cropMask"] is not None and not isinstance(item["cropMask"], str):
                    raise ValueError(f"Slide #{idx} img item #{item_idx} 'cropMask' must be a string")
                if kind == "table":
                    text_item_count += 1
                rect = item.get("rect")
                if not isinstance(rect, dict):
                    raise ValueError(f"Slide #{idx} {kind} item #{item_idx} must have a 'rect' object")
                for coord in ("x", "y", "w", "h"):
                    if not _is_finite_num(rect.get(coord)):
                        raise ValueError(f"Slide #{idx} {kind} item #{item_idx} rect missing finite '{coord}'")
                rx, ry, rw, rh = float(rect["x"]), float(rect["y"]), float(rect["w"]), float(rect["h"])
                if rw <= 0 or rh <= 0:
                    raise ValueError(f"Slide #{idx} {kind} item #{item_idx} has non-positive size: {rw}x{rh}")
                if check_sanity and (
                    rx + rw <= 0
                    or rx >= canvas_w
                    or ry + rh <= 0
                    or ry >= canvas_h
                    or rx < -canvas_w * 0.5
                    or ry < -canvas_h * 0.5
                    or rx + rw > canvas_w * 1.5
                    or ry + rh > canvas_h * 1.5
                ):
                    raise ValueError(
                        f"Sanity check failed on slide #{idx}: {kind} box ({rx},{ry},{rw},{rh}) outside canvas {canvas_w}x{canvas_h}"
                    )

        if check_sanity and slide.get("hasVisibleText") is True and text_item_count == 0:
            raise ValueError(
                f"Sanity check failed on slide #{idx}: slide has visible text in DOM but zero text items in manifest"
            )

    return manifest


def _normalize_asset_key_variants(raw_ref: str) -> list[str]:
    ref = str(raw_ref or "").strip()
    if not ref or ref.startswith("data:") or ref.startswith("blob:") or "\0" in ref:
        return []
    candidates: list[str] = [ref]
    parsed = urllib.parse.urlparse(ref)
    path_part = urllib.parse.unquote(parsed.path or "").replace("\\", "/").strip()
    if path_part:
        clean_path = path_part.lstrip("/")
        if clean_path and clean_path not in candidates:
            candidates.append(clean_path)
        m_api = re.match(r"^api/runs/[^/]+/assets/(.+)$", clean_path)
        if m_api:
            api_rel = m_api.group(1).lstrip("/")
            if api_rel and api_rel not in candidates:
                candidates.append(api_rel)

    expanded: list[str] = []
    for cand in candidates:
        if cand not in expanded:
            expanded.append(cand)
        no_up = re.sub(r"^(?:\.\./|\./)+", "", cand).lstrip("/")
        if no_up and no_up not in expanded:
            expanded.append(no_up)
        if no_up.startswith("web/"):
            without_web = no_up[4:]
            if without_web and without_web not in expanded:
                expanded.append(without_web)
        elif no_up.startswith("assets/"):
            with_web = f"web/{no_up}"
            if with_web not in expanded:
                expanded.append(with_web)
    return expanded


class _ManifestAssetResolver:
    """Resolves manifest asset references by URL, local path, data URI, or in-memory bytes."""

    def __init__(
        self,
        assets: Any,
        tmp_dir: Path,
        *,
        serve_root: Path | None = None,
        port: int | None = None,
        allowed_root: Path | None = None,
    ) -> None:
        self.tmp_dir = tmp_dir
        self.serve_root = serve_root.resolve() if serve_root is not None else None
        self.port = port
        self.allowed_root = allowed_root.resolve() if allowed_root is not None else None
        self.asset_dirs: list[Path] = []
        self.entries: dict[str, Any] = {}
        self._materialized: dict[str, Path] = {}

        if isinstance(assets, (str, Path)):
            p = Path(assets).resolve()
            if p.is_dir():
                self.asset_dirs.append(p)
        elif isinstance(assets, dict):
            for k, v in assets.items():
                self._register_entry(str(k), v)
        elif isinstance(assets, list):
            for item in assets:
                if not isinstance(item, dict):
                    continue
                key = str(
                    item.get("rel_path")
                    or item.get("captureId")
                    or item.get("name")
                    or item.get("src")
                    or ""
                ).strip()
                if key:
                    self._register_entry(key, item)

        for d in (self.serve_root, self.allowed_root):
            if d is not None and d not in self.asset_dirs and d.is_dir():
                self.asset_dirs.append(d)

    def _register_entry(self, key: str, value: Any) -> None:
        self.entries[key] = value
        for variant in _normalize_asset_key_variants(key):
            self.entries.setdefault(variant, value)
        if not key.lower().endswith(".png"):
            self.entries.setdefault(f"{key}.png", value)

    def _materialize_value(self, key_hint: str, val: Any) -> Path | None:
        if isinstance(val, Path):
            p = val.resolve()
            if self.allowed_root is not None and not _is_within_root(p, self.allowed_root) and not _is_within_root(p, self.tmp_dir.resolve()):
                return None
            return p if p.is_file() else None

        raw_bytes: bytes | None = None
        if isinstance(val, (bytes, bytearray, memoryview)):
            raw_bytes = bytes(val)
        elif isinstance(val, dict):
            if isinstance(val.get("bytes"), (bytes, bytearray, memoryview)):
                raw_bytes = bytes(val["bytes"])
            elif isinstance(val.get("path"), (str, Path)):
                return self._materialize_value(key_hint, Path(val["path"]))
            else:
                b64 = val.get("base64") or val.get("data_base64")
                if isinstance(b64, str) and b64.strip():
                    if b64.startswith("data:"):
                        return self._decode_data_uri(b64)
                    try:
                        raw_bytes = base64.b64decode(b64)
                    except Exception:
                        return None
        elif isinstance(val, str):
            s = val.strip()
            if not s:
                return None
            if s.startswith("data:"):
                return self._decode_data_uri(s)
            # Check if it's an existing path on disk within allowed roots
            if "\0" not in s and len(s) < 1024:
                cand_p = Path(s)
                if cand_p.is_absolute():
                    resolved = cand_p.resolve()
                    if (self.allowed_root is None or _is_within_root(resolved, self.allowed_root) or _is_within_root(resolved, self.tmp_dir.resolve())) and resolved.is_file():
                        return resolved
                else:
                    for root in self.asset_dirs:
                        boundary = self.allowed_root or root
                        resolved = (root / cand_p).resolve()
                        if _is_within_root(resolved, root) and _is_within_root(resolved, boundary) and resolved.is_file():
                            return resolved
            try:
                raw_bytes = base64.b64decode(s, validate=True)
            except Exception:
                return None

        if not raw_bytes:
            return None
        digest = hashlib.sha256(raw_bytes).hexdigest()[:16]
        ext = Path(key_hint.split("?")[0]).suffix.lower()
        if ext not in (".png", ".jpg", ".jpeg", ".webp", ".gif"):
            ext = ".png"
        out_p = self.tmp_dir / f"asset-{digest}{ext}"
        if not out_p.is_file():
            out_p.write_bytes(raw_bytes)
        return out_p

    def _decode_data_uri(self, uri: str) -> Path | None:
        m = re.match(r"^data:([^;,]+)?(?:;charset=[^;,]+)?(;base64)?,(.*)$", uri, re.DOTALL | re.IGNORECASE)
        if not m:
            return None
        mime = (m.group(1) or "image/png").strip().lower()
        is_b64 = bool(m.group(2))
        payload = m.group(3) or ""
        try:
            raw = base64.b64decode(payload) if is_b64 else urllib.parse.unquote_to_bytes(payload)
        except Exception:
            return None
        if not raw:
            return None
        ext = ".png"
        if "jpeg" in mime or "jpg" in mime:
            ext = ".jpg"
        elif "webp" in mime:
            ext = ".webp"
        elif "gif" in mime:
            ext = ".gif"
        digest = hashlib.sha256(raw).hexdigest()[:16]
        out_p = self.tmp_dir / f"data-{digest}{ext}"
        if not out_p.is_file():
            out_p.write_bytes(raw)
        return out_p

    def resolve_capture(self, capture_id: str) -> Path | None:
        if not capture_id:
            return None
        for cand in (capture_id, f"{capture_id}.png"):
            if cand in self._materialized:
                return self._materialized[cand]
            if cand in self.entries:
                p = self._materialize_value(cand, self.entries[cand])
                if p is not None:
                    self._materialized[cand] = p
                    return p
            for root in self.asset_dirs:
                boundary = self.allowed_root or root
                p = (root / cand).resolve()
                if _is_within_root(p, root) and _is_within_root(p, boundary) and p.is_file():
                    self._materialized[cand] = p
                    return p
        return None

    def resolve(self, src: str | None) -> Path | None:
        if not src or not isinstance(src, str):
            return None
        s = src.strip()
        if not s or "\0" in s or s.startswith("blob:"):
            return None
        if s in self._materialized:
            return self._materialized[s]
        if s.startswith("data:"):
            p = self._decode_data_uri(s)
            if p is not None:
                self._materialized[s] = p
            return p

        variants = _normalize_asset_key_variants(s)
        for v in variants:
            if v in self.entries:
                p = self._materialize_value(v, self.entries[v])
                if p is not None:
                    self._materialized[s] = p
                    return p

        if self.serve_root is not None and self.port is not None:
            p = _resolve_local_img_path(s, self.serve_root, self.port, allowed_root=self.allowed_root)
            if p is not None:
                self._materialized[s] = p
                return p

        parsed = urllib.parse.urlparse(s)
        if parsed.scheme in ("http", "https"):
            if self.port is not None:
                return None
            if parsed.hostname not in ("127.0.0.1", "localhost"):
                return None
        elif parsed.scheme:
            return None
        elif s.startswith("//"):
            return None

        for root in self.asset_dirs:
            boundary = self.allowed_root or root
            for v in variants:
                if "://" in v or v.startswith("/"):
                    continue
                parts = [pt for pt in v.replace("\\", "/").split("/") if pt]
                if not parts or any(pt in (".", "..") for pt in parts):
                    continue
                cand_p = (root / Path(*parts)).resolve()
                if _is_within_root(cand_p, root) and _is_within_root(cand_p, boundary) and cand_p.is_file():
                    self._materialized[s] = cand_p
                    return cand_p
        return None


def get_unfulfilled_capture_requests(
    manifest: dict[str, Any],
    assets: Any = None,
    *,
    allowed_root: Path | None = None,
) -> list[dict[str, Any]]:
    validate_slide_manifest(manifest)
    canvas = manifest["canvas"]
    canvas_w = float(canvas["width"])
    canvas_h = float(canvas["height"])
    unfulfilled: list[dict[str, Any]] = []

    with tempfile.TemporaryDirectory(prefix="h2p-cap-check-") as tmp_str:
        resolver = _ManifestAssetResolver(assets, Path(tmp_str), allowed_root=allowed_root)
        for slide_data in manifest.get("slides") or []:
            s_idx = int(slide_data.get("slideIdx") or 1)
            has_picture_bg = False
            if slide_data.get("hasBackgroundImage"):
                single_url = _extract_single_bg_url(slide_data.get("backgroundImageCss"))
                local_bg_p = resolver.resolve(single_url) if single_url else None
                if local_bg_p is not None:
                    has_picture_bg = True
                elif resolver.resolve_capture(f"s{s_idx}-bg") is not None:
                    has_picture_bg = True
                else:
                    unfulfilled.append(
                        {
                            "captureId": f"s{s_idx}-bg",
                            "kind": "slide_bg",
                            "slideIdx": s_idx,
                        }
                    )

            fg_emitted = 0
            for item in slide_data.get("items") or []:
                kind = item.get("kind")
                cid = str(item.get("captureId") or "").strip()
                if kind in ("transformed_visual", "gradient_box", "svg"):
                    if not cid or resolver.resolve_capture(cid) is None:
                        unfulfilled.append(
                            {
                                "captureId": cid or f"s{s_idx}-{kind}",
                                "kind": kind,
                                "slideIdx": s_idx,
                            }
                        )
                    fg_emitted += 1
                elif kind == "img":
                    r = item.get("rect") or {}
                    x, y, w, h = float(r.get("x", 0)), float(r.get("y", 0)), float(r.get("w", 0)), float(r.get("h", 0))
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
                        if can_direct_bg:
                            has_picture_bg = True
                            continue
                        if not cid or (
                            resolver.resolve_capture(f"{cid}-bg") is None
                            and resolver.resolve_capture(cid) is None
                        ):
                            unfulfilled.append(
                                {
                                    "captureId": cid or f"s{s_idx}-fullbleed-img",
                                    "kind": "slide_bg_with_bottom_img" if has_picture_bg else "img",
                                    "slideIdx": s_idx,
                                }
                            )
                        has_picture_bg = True
                        continue

                    if not item.get("needsCapture"):
                        local_p = resolver.resolve(item.get("src", ""))
                        if local_p is not None:
                            fg_emitted += 1
                            continue
                    if not cid or resolver.resolve_capture(cid) is None:
                        unfulfilled.append(
                            {
                                "captureId": cid or f"s{s_idx}-img",
                                "kind": "img",
                                "slideIdx": s_idx,
                            }
                        )
                    fg_emitted += 1
                elif kind == "table":
                    if int(item.get("nRows") or 0) >= 2 and int(item.get("nCols") or 0) >= 2:
                        fg_emitted += 1
                else:
                    fg_emitted += 1
    return unfulfilled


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
            curr_morph_ids.add(mid)
            for sh_idx, sh in enumerate(created_shapes):
                primary_name = f"!!{mid}"
                if m.get("counter") and sh.has_text_frame:
                    prop = sh._element.xpath("./*/p:cNvPr")[0]
                    prop.set("descr", (prop.get("descr", "") + " yf-counter=1").strip())
                if sh_idx == 0 and primary_name not in used_morph_names:
                    chosen_name = primary_name
                else:
                    ck = (mid, item_kind)
                    morph_kind_counts[ck] = morph_kind_counts.get(ck, 0) + 1
                    chosen_name = f"!!{mid}__{item_kind}_{morph_kind_counts[ck]}"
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
            if raw_trans == "morph" or (raw_trans == "auto" and bool(matched_morph_ids)):
                if matched_morph_ids or raw_trans == "morph":
                    t_dur = int(custom_dur) if custom_dur is not None else _motion_duration(prs, slide, preset_cfg["morph"])
                    applied_transition = _apply_slide_transition(slide, "morph", t_dur)
            elif raw_trans in ("prism", "push", "push-up", "wipe", "zoom", "blinds", "blinds-vert", "blinds-horz"):
                t_dur = int(custom_dur) if custom_dur is not None else preset_cfg.get(raw_trans, preset_cfg["push"])
                applied_transition = _apply_slide_transition(slide, raw_trans, t_dur)
            else:
                t_dur = int(custom_dur) if custom_dur is not None else preset_cfg["fade"]
                applied_transition = _apply_slide_transition(slide, "fade", t_dur)

    effective_anim_entries = [
        e
        for e in raw_anim_entries
        if not (applied_transition == "morph" and e.get("morph_id") and e["morph_id"] in matched_morph_ids)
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
