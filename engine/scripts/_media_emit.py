"""CSS 颜色/线性渐变解析、原生 <a:gradFill>、双轨 <asvg:svgBlip> 与图片最优压缩发射（由 html_to_pptx 拆出）。"""
from __future__ import annotations

import hashlib
import io
import math
from pathlib import Path
import re
import tempfile
from typing import Any

from lxml import etree
from PIL import Image, ImageOps
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.opc.package import Part
from pptx.opc.packuri import PackURI
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn
from pptx.util import Pt

CANVAS_W_PX = 1920.0
CANVAS_H_PX = 1080.0
EMU_PER_PX = 6350.0
PT_PER_PX = 0.5


def px_emu(px: float) -> int:
    return round(px * EMU_PER_PX)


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
