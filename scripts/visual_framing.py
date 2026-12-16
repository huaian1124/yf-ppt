"""杂志级图文构图引擎：Quiet-Zone 焦点避让、非线性缓动渐晕与原生 OOXML 图片矢量裁切。

- 渐晕生成与 CSS 序列化仅依赖 Python 标准库（兼容 python -S）；
- Quiet-Zone 先缩略再合成透明底（防大图内存膨胀与 DecompressionBomb），使用 zero-copy tobytes()；
- 原生渐晕与矢量裁切严格遵循 ECMA-376 CT_ShapeProperties 子元素顺序（xfrm -> geom -> fill -> ln -> effectLst）并清除默认阴影。
"""
from __future__ import annotations

import math
from pathlib import Path
import re
from typing import Any

CROP_MASK_KINDS: tuple[str, ...] = (
    "rounded",
    "arch",
    "capsule",
    "diagonal-left",
    "diagonal-right",
    "circle",
    "diamond",
    "semicircle-left",
    "semicircle-right",
)
_CROP_MASK_SET: frozenset[str] = frozenset(CROP_MASK_KINDS)
_NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
_NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
_HEX_RE = re.compile(r"^[0-9A-Fa-f]{6}$")


def _clean_hex(raw: str | None, fallback: str = "151311") -> str:
    s = str(raw or "").strip().lstrip("#")
    if len(s) == 3 and re.fullmatch(r"[0-9A-Fa-f]{3}", s):
        s = "".join(c * 2 for c in s)
    return s.upper() if _HEX_RE.match(s) else fallback.upper()


def _finite_pos(val: Any, name: str) -> float:
    if isinstance(val, bool) or not isinstance(val, (int, float)) or not math.isfinite(float(val)) or float(val) <= 0:
        raise ValueError(f"{name} 必须为有限正数：{val!r}")
    return float(val)


def _finite_num(val: Any, name: str) -> float:
    if isinstance(val, bool) or not isinstance(val, (int, float)) or not math.isfinite(float(val)):
        raise ValueError(f"{name} 必须为有限数字：{val!r}")
    return float(val)


def build_eased_scrim_stops(
    hex_color: str = "#151311",
    *,
    max_alpha: float = 0.76,
    steps: int = 5,
) -> list[tuple[float, str, float]]:
    """生成非线性缓动渐晕停点列表 [(position_0_1, '#RRGGBB', alpha_0_1), ...]（0% 透明 -> 100% 最暗）。"""
    hx = "#" + _clean_hex(hex_color, "151311")
    ma = float(max_alpha) if (not isinstance(max_alpha, bool) and isinstance(max_alpha, (int, float)) and math.isfinite(float(max_alpha))) else 0.76
    hi = max(0.0, min(1.0, ma))
    n = max(3, min(9, int(steps) if not isinstance(steps, bool) else 5))
    stops: list[tuple[float, str, float]] = []
    for i in range(n):
        t = i / (n - 1)
        eased = (t * t) * (3.0 - 2.0 * t) * 0.45 + (t ** 2.6) * 0.55
        alpha = round(max(0.0, min(1.0, eased * hi)), 4)
        stops.append((round(t, 4), hx, alpha))
    return stops


def eased_scrim_to_css(
    hex_color: str = "#151311",
    *,
    direction: str = "to left",
    max_alpha: float = 0.76,
    steps: int = 5,
) -> str:
    """将缓动渐晕停点序列化为 CSS linear-gradient(...)（direction 指向最暗落字边，如 'to left' 压暗左侧口袋）。"""
    stops = build_eased_scrim_stops(hex_color, max_alpha=max_alpha, steps=steps)
    hx = stops[0][1].lstrip("#")
    r, g, b = int(hx[0:2], 16), int(hx[2:4], 16), int(hx[4:6], 16)
    parts = [f"rgba({r}, {g}, {b}, {a:.3f}) {round(pos * 100, 1)}%" for pos, _, a in stops]
    return f"linear-gradient({direction}, {', '.join(parts)})"


def _clear_shape_shadow_strict(shp: Any) -> None:
    from lxml import etree

    shp.shadow.inherit = False
    sp_el = shp._element
    style_el = sp_el.find(f"{{{_NS_P}}}style")
    if style_el is not None:
        eff_ref = style_el.find(f"{{{_NS_A}}}effectRef")
        if eff_ref is not None:
            eff_ref.set("idx", "0")
    sp_pr = sp_el.spPr
    old_eff = sp_pr.find(f"{{{_NS_A}}}effectLst")
    if old_eff is not None:
        sp_pr.remove(old_eff)
    etree.SubElement(sp_pr, f"{{{_NS_A}}}effectLst")


def add_eased_scrim_shape(
    slide: Any,
    x: float,
    y: float,
    w: float,
    h: float,
    px: float,
    py: float,
    *,
    hex_color: str = "#151311",
    direction: str = "left",
    max_alpha: float = 0.76,
    steps: int = 5,
    name: str = "eased-scrim",
) -> Any:
    """向幻灯片写入严格符合 ECMA-376 顺序（xfrm->prstGeom->gradFill->ln->effectLst）的原生渐晕遮罩。"""
    from lxml import etree
    from pptx.enum.shapes import MSO_SHAPE

    x_f = _finite_num(x, "x")
    y_f = _finite_num(y, "y")
    w_f = _finite_pos(w, "w")
    h_f = _finite_pos(h, "h")
    px_f = _finite_pos(px, "px")
    py_f = _finite_pos(py, "py")

    # direction 表示最暗实色落点方向：left -> 180°（右透明到左最暗），right -> 0°，top -> 270°，bottom -> 90°
    ang_map = {
        "left": 180 * 60000,
        "right": 0,
        "top": 270 * 60000,
        "bottom": 90 * 60000,
    }
    ang = ang_map.get(str(direction or "left").strip().lower(), 180 * 60000)
    stops = build_eased_scrim_stops(hex_color, max_alpha=max_alpha, steps=steps)

    shp = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        round(x_f * px_f),
        round(y_f * py_f),
        max(1, round(w_f * px_f)),
        max(1, round(h_f * py_f)),
    )
    shp.name = name
    shp.line.fill.background()

    sp_pr = shp._element.spPr
    for tag in ("solidFill", "gradFill", "noFill", "blipFill", "pattFill", "grpFill"):
        old = sp_pr.find(f"{{{_NS_A}}}{tag}")
        if old is not None:
            sp_pr.remove(old)

    grad = etree.Element(f"{{{_NS_A}}}gradFill")
    grad.set("rotWithShape", "1")
    gs_lst = etree.SubElement(grad, f"{{{_NS_A}}}gsLst")
    for pos, hx, alpha in stops:
        gs = etree.SubElement(gs_lst, f"{{{_NS_A}}}gs")
        gs.set("pos", str(round(pos * 100000)))
        srgb = etree.SubElement(gs, f"{{{_NS_A}}}srgbClr")
        srgb.set("val", hx.lstrip("#"))
        al = etree.SubElement(srgb, f"{{{_NS_A}}}alpha")
        al.set("val", str(max(0, min(100000, round(alpha * 100000)))))
    lin = etree.SubElement(grad, f"{{{_NS_A}}}lin")
    lin.set("ang", str(ang))
    lin.set("scaled", "1")

    # 严格插在 <a:ln> 之前（prstGeom/custGeom 之后），满足 CT_ShapeProperties 顺序
    ln_el = sp_pr.find(f"{{{_NS_A}}}ln")
    if ln_el is not None:
        sp_pr.insert(list(sp_pr).index(ln_el), grad)
    else:
        sp_pr.append(grad)
    _clear_shape_shadow_strict(shp)
    return shp


def _build_crop_geom_xml(mask_kind: str) -> str:
    kind = str(mask_kind or "").strip().lower()
    if kind not in _CROP_MASK_SET:
        raise ValueError(f"不支持的矢量裁切蒙版：{mask_kind!r}（可选：{', '.join(CROP_MASK_KINDS)}）")
    if kind == "rounded":
        return (
            f'<a:prstGeom xmlns:a="{_NS_A}" prst="roundRect">'
            '<a:avLst><a:gd name="adj" fmla="val 12000"/></a:avLst>'
            "</a:prstGeom>"
        )
    if kind == "capsule":
        return (
            f'<a:prstGeom xmlns:a="{_NS_A}" prst="roundRect">'
            '<a:avLst><a:gd name="adj" fmla="val 50000"/></a:avLst>'
            "</a:prstGeom>"
        )
    if kind == "circle":
        return f'<a:prstGeom xmlns:a="{_NS_A}" prst="ellipse"><a:avLst/></a:prstGeom>'
    if kind == "diamond":
        return f'<a:prstGeom xmlns:a="{_NS_A}" prst="diamond"><a:avLst/></a:prstGeom>'
    if kind == "semicircle-left":
        # 贴左边缘直边、向右凸出的满盒半圆弧 ")"（适用于左侧弧盘/轮盘视觉）
        return (
            f'<a:custGeom xmlns:a="{_NS_A}">'
            "<a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/>"
            '<a:rect l="0" t="0" r="100000" b="100000"/>'
            '<a:pathLst><a:path w="100000" h="100000">'
            '<a:moveTo><a:pt x="0" y="0"/></a:moveTo>'
            '<a:arcTo wR="100000" hR="50000" stAng="16200000" swAng="10800000"/>'
            "<a:close/>"
            "</a:path></a:pathLst>"
            "</a:custGeom>"
        )
    if kind == "semicircle-right":
        # 贴右边缘直边、向左凸出的满盒半圆弧 "("（适用于右侧弧盘/轮盘视觉）
        return (
            f'<a:custGeom xmlns:a="{_NS_A}">'
            "<a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/>"
            '<a:rect l="0" t="0" r="100000" b="100000"/>'
            '<a:pathLst><a:path w="100000" h="100000">'
            '<a:moveTo><a:pt x="100000" y="0"/></a:moveTo>'
            '<a:arcTo wR="100000" hR="50000" stAng="16200000" swAng="-10800000"/>'
            "<a:close/>"
            "</a:path></a:pathLst>"
            "</a:custGeom>"
        )
    if kind == "arch":
        return (
            f'<a:prstGeom xmlns:a="{_NS_A}" prst="round2SameRect">'
            '<a:avLst><a:gd name="adj1" fmla="val 50000"/><a:gd name="adj2" fmla="val 0"/></a:avLst>'
            "</a:prstGeom>"
        )
    if kind == "diagonal-left":
        pts = ((14000, 0), (100000, 0), (100000, 100000), (0, 100000))
    else:
        pts = ((0, 0), (100000, 0), (86000, 100000), (0, 100000))
    segs = [f'<a:moveTo><a:pt x="{pts[0][0]}" y="{pts[0][1]}"/></a:moveTo>']
    for px_i, py_i in pts[1:]:
        segs.append(f'<a:lnTo><a:pt x="{px_i}" y="{py_i}"/></a:lnTo>')
    segs.append("<a:close/>")
    return (
        f'<a:custGeom xmlns:a="{_NS_A}">'
        "<a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/>"
        '<a:rect l="0" t="0" r="100000" b="100000"/>'
        f'<a:pathLst><a:path w="100000" h="100000">{"".join(segs)}</a:path></a:pathLst>'
        "</a:custGeom>"
    )


def apply_native_image_crop_shape(pic_shape: Any, mask_kind: str) -> str:
    """给原生 PPTX Picture 施加可编辑 OOXML 矢量蒙版裁切，严格插在 xfrm 之后。"""
    from lxml import etree

    kind = str(mask_kind or "").strip().lower()
    geom_el = etree.fromstring(_build_crop_geom_xml(kind))
    sp_pr = getattr(getattr(pic_shape, "_element", None), "spPr", None)
    if sp_pr is None:
        raise ValueError("目标对象缺少 spPr 节点，无法施加矢量裁切。")

    # 先清理全部旧几何节点，再重定位 xfrm，避免原顺序异常时插入偏移
    for child in list(sp_pr):
        if child.tag.rsplit("}", 1)[-1] in ("prstGeom", "custGeom"):
            sp_pr.remove(child)
    xfrm = sp_pr.find(f"{{{_NS_A}}}xfrm")
    insert_idx = (list(sp_pr).index(xfrm) + 1) if xfrm is not None else 0
    sp_pr.insert(insert_idx, geom_el)
    return kind


def detect_quiet_zone(image_path: Path | str) -> dict[str, Any]:
    """基于灰度梯度能量与局部亮度方差定位照片最安静落字区（先缩略防 OOM，方向与渐晕严格对齐）。"""
    from PIL import Image, UnidentifiedImageError

    path = Path(image_path)
    if not path.is_file():
        raise FileNotFoundError(f"图片不存在：{path}")
    try:
        with Image.open(path) as raw:
            orig_w, orig_h = raw.size
            if orig_w <= 0 or orig_h <= 0:
                raise ValueError(f"图片尺寸非法：{orig_w}x{orig_h}")
            # 先缩放至 <=240x135 再合成透明底，彻底避免大图 RGBA 分配数百 MB 内存
            thumb = raw.copy()
            thumb.thumbnail((240, 135), Image.Resampling.BILINEAR)
            if thumb.mode in ("RGBA", "LA") or (thumb.mode == "P" and "transparency" in thumb.info):
                rgba = thumb.convert("RGBA")
                canvas = Image.new("RGBA", rgba.size, (246, 242, 234, 255))
                gray = Image.alpha_composite(canvas, rgba).convert("L")
            else:
                gray = thumb.convert("L")
            w, h = gray.size
            pixels = gray.tobytes()
    except (UnidentifiedImageError, OSError, Image.DecompressionBombError) as exc:
        raise ValueError(f"无法读取图片 {path}：{exc}") from exc

    def _region_metrics(x0: int, y0: int, x1: int, y1: int) -> tuple[float, float, float]:
        x0, y0 = max(0, x0), max(0, y0)
        x1, y1 = max(x0 + 1, min(w, x1)), max(y0 + 1, min(h, y1))
        count = 0
        s_val = 0.0
        s_sq = 0.0
        edge_sum = 0.0
        edge_cnt = 0
        for yy in range(y0, y1):
            row_off = yy * w
            for xx in range(x0, x1):
                v = pixels[row_off + xx]
                s_val += v
                s_sq += v * v
                count += 1
                if xx + 1 < x1:
                    edge_sum += abs(v - pixels[row_off + xx + 1])
                    edge_cnt += 1
                if yy + 1 < y1:
                    edge_sum += abs(v - pixels[row_off + w + xx])
                    edge_cnt += 1
        mean_l = (s_val / count) if count else 128.0
        var_l = max(0.0, (s_sq / count) - mean_l * mean_l) if count else 0.0
        std_l = math.sqrt(var_l) / 128.0
        mean_edge = (edge_sum / edge_cnt) / 255.0 if edge_cnt else 0.0
        clutter = round(min(1.0, 0.65 * (mean_edge * 4.0) + 0.35 * std_l), 4)
        return clutter, round(mean_l / 255.0, 4), round(std_l, 4)

    regions = {
        "left": (0, 0, max(1, round(w * 0.42)), h),
        "right": (min(w - 1, round(w * 0.58)), 0, w, h),
        "top": (0, 0, w, max(1, round(h * 0.38))),
        "bottom": (0, min(h - 1, round(h * 0.62)), w, h),
    }
    scores: dict[str, dict[str, float]] = {}
    for name, box in regions.items():
        clutter, lum, std = _region_metrics(*box)
        scores[name] = {"clutter": clutter, "luminance": lum, "std": std}

    best = min(scores.keys(), key=lambda k: (scores[k]["clutter"], scores[k]["std"], k))
    best_lum = scores[best]["luminance"]
    suggested_ink = "#F4EFE6" if best_lum < 0.48 else "#181615"
    scrim_hex = "#151311" if best_lum < 0.48 else "#F6F2EA"
    needs_scrim = scores[best]["clutter"] >= 0.18 or (0.35 <= best_lum <= 0.62)
    # CSS 渐晕从 0%(透明) -> 100%(最暗)，方向必须指向落字区（如 best=='left' -> 'to left' 压暗左侧）
    css_dir_map = {"left": "to left", "right": "to right", "top": "to top", "bottom": "to bottom"}
    layout_map = {
        "left": ".layout-pocket",
        "right": ".layout-pocket.is-right",
        "bottom": ".layout-focus-top",
        "top": ".layout-pocket.is-top",
    }
    return {
        "ok": True,
        "image": str(path),
        "source_size": [orig_w, orig_h],
        "recommended_pocket": best,
        "layout_class": layout_map[best],
        "suggested_ink": suggested_ink,
        "needs_scrim": needs_scrim,
        "scrim_css": eased_scrim_to_css(scrim_hex, direction=css_dir_map[best]),
        "scores": scores,
    }
