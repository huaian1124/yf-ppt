#!/usr/bin/env python3
"""yf-ppt v3.3 高阶图表扩展：双轴组合图 (combo) 与低饱和热力评分矩阵 (heatmap)。

校验与矢量 SVG 渲染函数 100% 仅依赖 Python 标准库（完整兼容 `python -S`）。
仅在 `add_v33_native_chart` 内部按需延迟导入 `python-pptx`。
"""
from __future__ import annotations

import html
import math
import re
from typing import Any

EXTRA_ADV_CHART_KINDS = ("combo", "heatmap")

_XML_ILLEGAL_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")
_DARK_INK_FALLBACK = "181A1F"
_LIGHT_INK_FALLBACK = "FAF8F5"


def _sanitize_xml(raw: Any) -> str:
    """剔除非法 XML 1.0 控制字符。"""
    if raw is None:
        return ""
    return _XML_ILLEGAL_RE.sub("", str(raw)).strip()


def _esc(raw: Any) -> str:
    """清洗控制字符并执行完整 HTML/SVG 属性与文本转义。"""
    return html.escape(_sanitize_xml(raw), quote=True)


def _is_finite_num(val: Any) -> bool:
    """判断是否为有限实数（严格拒绝 bool / NaN / Inf）。"""
    if isinstance(val, bool):
        return False
    if not isinstance(val, (int, float)):
        return False
    return math.isfinite(float(val))


def _norm_hex(code: Any, fallback: str) -> str:
    """规整为无 # 的 6 位大写十六进制色值。"""
    s = str(code or "").strip().lstrip("#").upper()
    if len(s) == 6 and all(c in "0123456789ABCDEF" for c in s):
        return s
    return fallback


def _hex_to_rgb(h: str) -> tuple[int, int, int]:
    """6 位 hex 转 (R, G, B)。"""
    hh = _norm_hex(h, "8A857C")
    return int(hh[0:2], 16), int(hh[2:4], 16), int(hh[4:6], 16)


def _rgb_to_hex(r: float, g: float, b: float) -> str:
    """(R, G, B) 转 6 位大写 hex。"""
    ri = max(0, min(255, int(round(r))))
    gi = max(0, min(255, int(round(g))))
    bi = max(0, min(255, int(round(b))))
    return f"{ri:02X}{gi:02X}{bi:02X}"


def _lerp_hex(c1: str, c2: str, t: float) -> str:
    """在两个 hex 色值之间进行平滑线性插值。"""
    tc = max(0.0, min(1.0, float(t)))
    r1, g1, b1 = _hex_to_rgb(c1)
    r2, g2, b2 = _hex_to_rgb(c2)
    return _rgb_to_hex(r1 + (r2 - r1) * tc, g1 + (g2 - g1) * tc, b1 + (b2 - b1) * tc)


def _relative_luminance(hex_color: str) -> float:
    """按 WCAG 2.1 公式计算相对亮度。"""
    r, g, b = _hex_to_rgb(hex_color)
    channels: list[float] = []
    for c in (r, g, b):
        s = c / 255.0
        channels.append(s / 12.92 if s <= 0.03928 else ((s + 0.055) / 1.055) ** 2.4)
    return 0.2126 * channels[0] + 0.7152 * channels[1] + 0.0722 * channels[2]


def _contrast_ratio(c1: str, c2: str) -> float:
    """计算两色之间的 WCAG 对比度。"""
    l1 = _relative_luminance(c1)
    l2 = _relative_luminance(c2)
    hi, lo = (l1, l2) if l1 >= l2 else (l2, l1)
    return (hi + 0.05) / (lo + 0.05)


def _pick_readable_ink(bg_hex: str, dark_ink: str, light_ink: str) -> str:
    """依据背景真实相对亮度与 WCAG 对比度选择最清晰的深墨或浅白字。"""
    # 中深底色（相对亮度 <= 0.34）优先使用浅白字，避免临界灰蓝底上黑字发闷
    if _relative_luminance(bg_hex) <= 0.34:
        return light_ink if _contrast_ratio(bg_hex, light_ink) >= 4.5 else _LIGHT_INK_FALLBACK
    c_dark = _contrast_ratio(bg_hex, dark_ink)
    c_light = _contrast_ratio(bg_hex, light_ink)
    if c_dark >= c_light:
        return dark_ink if c_dark >= 4.5 else _DARK_INK_FALLBACK
    return light_ink if c_light >= 4.5 else _LIGHT_INK_FALLBACK


def _nice_max(val: float) -> float:
    """计算视觉整洁的刻度上限。"""
    if val <= 0:
        return 10.0
    exp = math.floor(math.log10(val))
    frac = val / (10.0 ** exp)
    if frac <= 1.0:
        nice = 1.0
    elif frac <= 2.0:
        nice = 2.0
    elif frac <= 2.5:
        nice = 2.5
    elif frac <= 5.0:
        nice = 5.0
    else:
        nice = 10.0
    return nice * (10.0 ** exp)


def _fmt_num(val: float, fmt: str | None = None, unit: str = "") -> str:
    """格式化数据标签：未指定 fmt 时整数自动去 .0。"""
    if fmt:
        try:
            txt = fmt.format(val)
        except Exception:
            txt = f"{val:.1f}"
    elif float(val).is_integer():
        txt = f"{int(val)}"
    else:
        txt = f"{val:.1f}"
    return f"{txt}{unit}" if unit else txt


def _extract_palette(tok: dict[str, Any], spec: dict[str, Any] | None = None) -> dict[str, str]:
    """规整令牌色板并自动拉开双轴柱/线冷暖对比（绝不使用默认 Tailwind 蓝紫灰）。"""
    series = tok.get("series") or []
    surface = _norm_hex(tok.get("surface"), "FFFFFF")
    is_dark = _relative_luminance(surface) < 0.25
    accent = _norm_hex(tok.get("accent"), "B44A34")
    total_c = _norm_hex(tok.get("total"), "2F557F")

    bar_spec_c = (spec or {}).get("bar_series", {}).get("color") if isinstance(spec, dict) else None
    line_spec_c = (spec or {}).get("line_series", {}).get("color") if isinstance(spec, dict) else None

    # 柱体采用沉稳冷灰蓝/总计色（与表面混合 12% 降低压迫感），折线采用暖青铜/琥珀金形成清晰主次
    raw_bar = _norm_hex(bar_spec_c, "") or _norm_hex(series[0] if len(series) > 0 else "", "") or total_c
    bar_color = _lerp_hex(raw_bar, surface, 0.14) if not bar_spec_c else raw_bar

    warm_default = "E0A858" if is_dark else "9E6B24"
    if line_spec_c:
        line_color = _norm_hex(line_spec_c, warm_default)
    else:
        # 若主色本身与柱体色差过小，自动切换为高对比暖青铜/金，确保双轴一眼区分
        br, bg_c, bb = _hex_to_rgb(bar_color)
        ar, ag, ab = _hex_to_rgb(accent)
        dist = math.sqrt((br - ar) ** 2 + (bg_c - ag) ** 2 + (bb - ab) ** 2)
        line_color = accent if dist >= 95.0 else warm_default
    # 确保折线文字色在底板上至少具备 4.5:1 可读对比度
    line_label_color = line_color
    if _contrast_ratio(surface, line_label_color) < 4.5:
        line_label_color = "F2C272" if is_dark else "825314"

    return {
        "bg": _norm_hex(tok.get("bg"), "F6F2EB"),
        "surface": surface,
        "ink": _norm_hex(tok.get("ink"), "231F1B"),
        "muted": _norm_hex(tok.get("muted"), "57534E"),
        "hairline": _norm_hex(tok.get("hairline"), "D8D0C3"),
        "accent": accent,
        "accent_text": _norm_hex(tok.get("accent_text"), _LIGHT_INK_FALLBACK),
        "bar_color": bar_color,
        "line_color": line_color,
        "line_label_color": line_label_color,
    }


def validate_v33_chart_spec(spec: dict[str, Any]) -> None:
    """校验 combo 与 heatmap 图表规范字典（纯标准库）。"""
    if not isinstance(spec, dict):
        raise ValueError("图表 spec 必须是 dict。")
    cid = str(spec.get("id") or "").strip()
    if not cid:
        raise ValueError("图表 spec 缺少非空字段 'id'。")
    kind = str(spec.get("kind") or spec.get("type") or "").strip().lower()
    if kind not in EXTRA_ADV_CHART_KINDS:
        raise ValueError(f"不支持的 v3.3 图表类型：{kind}，仅支持 {EXTRA_ADV_CHART_KINDS}。")

    if kind == "combo":
        cats = spec.get("categories")
        if not isinstance(cats, list) or len(cats) < 2:
            raise ValueError("combo 图表 'categories' 必须为长度 >= 2 的列表。")
        n = len(cats)
        for key in ("bar_series", "line_series"):
            ser = spec.get(key)
            if not isinstance(ser, dict):
                raise ValueError(f"combo 图表缺少字典字段 '{key}'。")
            if not str(ser.get("name") or "").strip():
                raise ValueError(f"combo 图表 '{key}.name' 不能为空。")
            vals = ser.get("values")
            if not isinstance(vals, list) or len(vals) != n:
                raise ValueError(f"combo 图表 '{key}.values' 长度必须与 categories ({n}) 一致。")
            for i, v in enumerate(vals):
                if not _is_finite_num(v):
                    raise ValueError(f"combo 图表 '{key}.values[{i}]' 必须是有限实数。")

    elif kind == "heatmap":
        rows = spec.get("rows")
        cols = spec.get("cols")
        vals = spec.get("values")
        if not isinstance(rows, list) or len(rows) < 2:
            raise ValueError("heatmap 图表 'rows' 必须为长度 >= 2 的列表。")
        if not isinstance(cols, list) or len(cols) < 2:
            raise ValueError("heatmap 图表 'cols' 必须为长度 >= 2 的列表。")
        if not isinstance(vals, list) or len(vals) != len(rows):
            raise ValueError(f"heatmap 图表 'values' 行数必须等于 len(rows) ({len(rows)})。")
        for r_i, row in enumerate(vals):
            if not isinstance(row, list) or len(row) != len(cols):
                raise ValueError(f"heatmap 图表 'values[{r_i}]' 列数必须等于 len(cols) ({len(cols)})。")
            for c_i, v in enumerate(row):
                if not _is_finite_num(v):
                    raise ValueError(f"heatmap 图表 'values[{r_i}][{c_i}]' 必须是有限实数。")
        if "min_val" in spec and spec["min_val"] is not None and not _is_finite_num(spec["min_val"]):
            raise ValueError("heatmap 图表 'min_val' 必须是有限实数。")
        if "max_val" in spec and spec["max_val"] is not None and not _is_finite_num(spec["max_val"]):
            raise ValueError("heatmap 图表 'max_val' 必须是有限实数。")


def _render_combo_svg(spec: dict[str, Any], pal: dict[str, str], width: float, height: float) -> str:
    """渲染出版级双轴组合图 SVG（纯标准库）。"""
    title = _sanitize_xml(spec.get("title") or "双轴组合分析")
    cats = [_sanitize_xml(c) for c in spec["categories"]]
    bar_ser = spec["bar_series"]
    line_ser = spec["line_series"]
    b_name = _sanitize_xml(bar_ser["name"])
    l_name = _sanitize_xml(line_ser["name"])
    b_unit = _sanitize_xml(bar_ser.get("unit") or "")
    l_unit = _sanitize_xml(line_ser.get("unit") or "")
    b_vals = [float(v) for v in bar_ser["values"]]
    l_vals = [float(v) for v in line_ser["values"]]

    b_max = _nice_max(max(max(b_vals), 0.0) * 1.15)
    l_min = min(l_vals)
    l_max_raw = max(l_vals)
    l_low = 0.0 if l_min >= 0 else l_min * 1.15
    l_high = _nice_max(max(l_max_raw, 0.0) * 1.18)
    if l_high <= l_low:
        l_high = l_low + 10.0

    pad_l, pad_r, pad_t, pad_b = 72.0, 72.0, 88.0, 62.0
    plot_w = max(120.0, width - pad_l - pad_r)
    plot_h = max(120.0, height - pad_t - pad_b)
    n = len(cats)
    step = plot_w / n
    bar_w = min(56.0, step * 0.48)

    parts: list[str] = [
        f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {width:.0f} {height:.0f}" '
        f'width="100%" height="100%" role="img" aria-label="{_esc(title)}">',
        f'<rect x="0" y="0" width="{width:.0f}" height="{height:.0f}" rx="12" fill="#{pal["surface"]}" '
        f'stroke="#{pal["hairline"]}" stroke-width="1"/>',
        # 顶栏图题
        f'<text x="{pad_l:.1f}" y="42" font-size="22" font-weight="700" fill="#{pal["ink"]}" '
        f'font-family="PingFang SC, Microsoft YaHei, sans-serif">{_esc(title)}</text>',
        # 图例：左柱色块 + 右折线色点
        f'<rect x="{width - pad_r - 240:.1f}" y="26" width="14" height="14" rx="3" fill="#{pal["bar_color"]}"/>',
        f'<text x="{width - pad_r - 220:.1f}" y="38" font-size="13" fill="#{pal["muted"]}" '
        f'font-family="PingFang SC, Microsoft YaHei, sans-serif">{_esc(b_name)}</text>',
        f'<line x1="{width - pad_r - 120:.1f}" y1="33" x2="{width - pad_r - 96:.1f}" y2="33" '
        f'stroke="#{pal["line_color"]}" stroke-width="3" stroke-linecap="round"/>',
        f'<circle cx="{width - pad_r - 108:.1f}" cy="33" r="4.5" fill="#{pal["line_color"]}" '
        f'stroke="#{pal["surface"]}" stroke-width="2"/>',
        f'<text x="{width - pad_r - 90:.1f}" y="38" font-size="13" fill="#{pal["muted"]}" '
        f'font-family="PingFang SC, Microsoft YaHei, sans-serif">{_esc(l_name)}</text>',
    ]

    # 极淡虚线水平网格 + 左右双轴刻度
    ticks = 4
    for i in range(ticks + 1):
        ratio = i / ticks
        yy = pad_t + plot_h * (1.0 - ratio)
        dash = 'stroke-dasharray="4,4"' if i > 0 else ""
        parts.append(
            f'<line x1="{pad_l:.1f}" y1="{yy:.1f}" x2="{width - pad_r:.1f}" y2="{yy:.1f}" '
            f'stroke="#{pal["hairline"]}" stroke-width="1" {dash}/>'
        )
        bv = b_max * ratio
        lv = l_low + (l_high - l_low) * ratio
        parts.append(
            f'<text x="{pad_l - 10:.1f}" y="{yy + 4:.1f}" text-anchor="end" font-size="12" '
            f'fill="#{pal["muted"]}" font-family="PingFang SC, Microsoft YaHei, sans-serif">'
            f'{_esc(_fmt_num(bv, unit=b_unit))}</text>'
        )
        parts.append(
            f'<text x="{width - pad_r + 10:.1f}" y="{yy + 4:.1f}" text-anchor="start" font-size="12" '
            f'fill="#{pal["line_label_color"]}" font-family="PingFang SC, Microsoft YaHei, sans-serif">'
            f'{_esc(_fmt_num(lv, unit=l_unit))}</text>'
        )

    # 柱体 + 柱顶直标 + X 轴类目
    bar_tops: list[float] = []
    line_pts: list[tuple[float, float]] = []
    for idx, cat in enumerate(cats):
        cx = pad_l + step * (idx + 0.5)
        bv = max(0.0, b_vals[idx])
        bh = (bv / b_max) * plot_h if b_max > 0 else 0.0
        by = pad_t + plot_h - bh
        bar_tops.append(by)
        parts.append(
            f'<rect x="{cx - bar_w / 2:.1f}" y="{by:.1f}" width="{bar_w:.1f}" height="{max(2.0, bh):.1f}" '
            f'rx="5" fill="#{pal["bar_color"]}" fill-opacity="0.88"/>'
        )
        parts.append(
            f'<text x="{cx:.1f}" y="{by - 8:.1f}" text-anchor="middle" font-size="12" font-weight="600" '
            f'fill="#{pal["ink"]}" font-family="PingFang SC, Microsoft YaHei, sans-serif">'
            f'{_esc(_fmt_num(b_vals[idx], unit=b_unit))}</text>'
        )
        parts.append(
            f'<text x="{cx:.1f}" y="{pad_t + plot_h + 26:.1f}" text-anchor="middle" font-size="13" '
            f'fill="#{pal["ink"]}" font-family="PingFang SC, Microsoft YaHei, sans-serif">{_esc(cat)}</text>'
        )
        ly = pad_t + plot_h * (1.0 - (l_vals[idx] - l_low) / (l_high - l_low))
        line_pts.append((cx, ly))

    # 折线路径
    poly = " ".join(f"{x:.1f},{y:.1f}" for x, y in line_pts)
    parts.append(
        f'<polyline points="{poly}" fill="none" stroke="#{pal["line_color"]}" '
        f'stroke-width="3" stroke-linecap="round" stroke-linejoin="round"/>'
    )

    # 白边铆钉节点 + 带底衬的防遮挡高对比数据标签
    for idx, (lx, ly) in enumerate(line_pts):
        parts.append(
            f'<circle cx="{lx:.1f}" cy="{ly:.1f}" r="5.5" fill="#{pal["line_color"]}" '
            f'stroke="#{pal["surface"]}" stroke-width="2.2"/>'
        )
        # 若折线点靠近柱顶，优先错位至点下方并加表面色圆角胶囊衬底，彻底消除压柱不可读与贴脸碰撞
        near_bar_top = abs(ly - bar_tops[idx]) < 34.0
        label_y = ly + 26.0 if near_bar_top else ly - 14.0
        lbl_txt = _fmt_num(l_vals[idx], unit=l_unit)
        pill_w = max(46.0, len(lbl_txt) * 8.8 + 14.0)
        parts.append(
            f'<rect x="{lx - pill_w / 2:.1f}" y="{label_y - 14.0:.1f}" width="{pill_w:.1f}" height="20.0" '
            f'rx="4" fill="#{pal["surface"]}" fill-opacity="0.94" stroke="#{pal["line_color"]}" stroke-width="0.9"/>'
        )
        parts.append(
            f'<text x="{lx:.1f}" y="{label_y:.1f}" text-anchor="middle" font-size="12" font-weight="700" '
            f'fill="#{pal["line_label_color"]}" font-family="PingFang SC, Microsoft YaHei, sans-serif">'
            f'{_esc(lbl_txt)}</text>'
        )

    parts.append("</svg>")
    return "".join(parts)


def _render_heatmap_svg(spec: dict[str, Any], pal: dict[str, str], width: float, height: float) -> str:
    """渲染低饱和热力评分矩阵 SVG（纯标准库）。"""
    title = _sanitize_xml(spec.get("title") or "热力评分矩阵")
    rows = [_sanitize_xml(r) for r in spec["rows"]]
    cols = [_sanitize_xml(c) for c in spec["cols"]]
    vals = [[float(v) for v in row] for row in spec["values"]]
    unit = _sanitize_xml(spec.get("unit") or "")
    value_fmt = spec.get("value_fmt")

    flat = [v for row in vals for v in row]
    v_min = float(spec["min_val"]) if spec.get("min_val") is not None else min(flat)
    v_max = float(spec["max_val"]) if spec.get("max_val") is not None else max(flat)
    span = (v_max - v_min) if v_max > v_min else 1.0

    pad_l, pad_r, pad_t, pad_b = 148.0, 40.0, 108.0, 34.0
    n_r, n_c = len(rows), len(cols)
    grid_w = max(120.0, width - pad_l - pad_r)
    grid_h = max(120.0, height - pad_t - pad_b)
    gap = 6.0
    cell_w = (grid_w - gap * (n_c - 1)) / n_c
    cell_h = (grid_h - gap * (n_r - 1)) / n_r

    grad_id = f"hm-grad-{re.sub(r'[^a-zA-Z0-9_-]', '', str(spec['id']))}"
    parts: list[str] = [
        f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {width:.0f} {height:.0f}" '
        f'width="100%" height="100%" role="img" aria-label="{_esc(title)}">',
        "<defs>",
        f'<linearGradient id="{_esc(grad_id)}" x1="0%" y1="0%" x2="100%" y2="0%">',
        f'<stop offset="0%" stop-color="#{pal["surface"]}"/>',
        f'<stop offset="100%" stop-color="#{pal["accent"]}"/>',
        "</linearGradient>",
        "</defs>",
        f'<rect x="0" y="0" width="{width:.0f}" height="{height:.0f}" rx="12" fill="#{pal["surface"]}" '
        f'stroke="#{pal["hairline"]}" stroke-width="1"/>',
        # 顶栏图题
        f'<text x="36" y="44" font-size="22" font-weight="700" fill="#{pal["ink"]}" '
        f'font-family="PingFang SC, Microsoft YaHei, sans-serif">{_esc(title)}</text>',
        # 右上角色阶图例条
        f'<text x="{width - pad_r - 196:.1f}" y="39" text-anchor="end" font-size="12" '
        f'fill="#{pal["muted"]}" font-family="PingFang SC, Microsoft YaHei, sans-serif">'
        f'{_esc(_fmt_num(v_min, value_fmt, unit))}</text>',
        f'<rect x="{width - pad_r - 188:.1f}" y="28" width="136" height="12" rx="6" '
        f'fill="url(#{_esc(grad_id)})" stroke="#{pal["hairline"]}" stroke-width="0.8"/>',
        f'<text x="{width - pad_r - 44:.1f}" y="39" text-anchor="start" font-size="12" '
        f'fill="#{pal["muted"]}" font-family="PingFang SC, Microsoft YaHei, sans-serif">'
        f'{_esc(_fmt_num(v_max, value_fmt, unit))}</text>',
    ]

    # 顶部列标签
    for c_i, col_label in enumerate(cols):
        cx = pad_l + c_i * (cell_w + gap) + cell_w / 2.0
        parts.append(
            f'<text x="{cx:.1f}" y="{pad_t - 16:.1f}" text-anchor="middle" font-size="13" font-weight="600" '
            f'fill="#{pal["ink"]}" font-family="PingFang SC, Microsoft YaHei, sans-serif">{_esc(col_label)}</text>'
        )

    # 行标签与数据单元格
    for r_i, row_label in enumerate(rows):
        ry = pad_t + r_i * (cell_h + gap)
        parts.append(
            f'<text x="{pad_l - 14:.1f}" y="{ry + cell_h / 2.0 + 5:.1f}" text-anchor="end" font-size="13" '
            f'font-weight="600" fill="#{pal["ink"]}" font-family="PingFang SC, Microsoft YaHei, sans-serif">'
            f'{_esc(row_label)}</text>'
        )
        for c_i in range(n_c):
            rx = pad_l + c_i * (cell_w + gap)
            val = vals[r_i][c_i]
            t = max(0.0, min(1.0, (val - v_min) / span))
            fill_hex = _lerp_hex(pal["surface"], pal["accent"], 0.10 + 0.86 * t)
            ink_hex = _pick_readable_ink(fill_hex, pal["ink"], _LIGHT_INK_FALLBACK)
            parts.append(
                f'<rect x="{rx:.1f}" y="{ry:.1f}" width="{cell_w:.1f}" height="{cell_h:.1f}" rx="6" '
                f'fill="#{fill_hex}" stroke="#{pal["hairline"]}" stroke-width="0.6"/>'
            )
            parts.append(
                f'<text x="{rx + cell_w / 2.0:.1f}" y="{ry + cell_h / 2.0 + 5:.1f}" text-anchor="middle" '
                f'font-size="14" font-weight="700" fill="#{ink_hex}" '
                f'font-family="PingFang SC, Microsoft YaHei, sans-serif">{_esc(_fmt_num(val, value_fmt, unit))}</text>'
            )

    parts.append("</svg>")
    return "".join(parts)


def render_v33_chart_svg(
    spec: dict[str, Any],
    tok: dict[str, Any],
    *,
    width: float = 960.0,
    height: float = 520.0,
) -> str:
    """渲染 v3.3 高阶图表矢量 SVG（兼容 `python -S` 纯标准库）。"""
    validate_v33_chart_spec(spec)
    pal = _extract_palette(tok, spec)
    kind = str(spec.get("kind") or spec.get("type") or "").strip().lower()
    if kind == "combo":
        return _render_combo_svg(spec, pal, float(width), float(height))
    return _render_heatmap_svg(spec, pal, float(width), float(height))


def _apply_ea_font(run: Any, font_name: str) -> None:
    """在底层 XML 上锁定东亚中文字体 `<a:ea>`。"""
    from pptx.oxml.ns import qn
    from pptx.oxml import parse_xml

    rPr = run._r.get_or_add_rPr()
    ea = rPr.find(qn("a:ea"))
    safe_font = _sanitize_xml(font_name) or "Microsoft YaHei"
    if ea is None:
        ea = parse_xml(f'<a:ea xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" typeface="{html.escape(safe_font, quote=True)}"/>')
        rPr.append(ea)
    else:
        ea.set("typeface", safe_font)


def _style_run(helpers: dict[str, Any], run: Any, size_pt: float, color_hex: str, bold: bool, font_name: str) -> None:
    """调用宿主 helpers 设置文字样式并确保锁定 `<a:ea>`。"""
    setter = helpers.get("set_run_style")
    if callable(setter):
        setter(run, size_pt, color_hex, bold=bold, font_name=font_name)
    else:
        from pptx.dml.color import RGBColor
        from pptx.util import Pt

        run.font.size = Pt(size_pt)
        run.font.bold = bold
        run.font.name = font_name
        r, g, b = _hex_to_rgb(color_hex)
        run.font.color.rgb = RGBColor(r, g, b)
    _apply_ea_font(run, font_name)


def _clear_shadow(helpers: dict[str, Any], shape: Any) -> None:
    """清除形状默认阴影（兼容 GraphicFrame / Table 无 shadow 属性）。"""
    fn = helpers.get("clear_shadow") if isinstance(helpers, dict) else None
    if callable(fn):
        try:
            fn(shape)
        except (NotImplementedError, AttributeError):
            pass


def _add_textbox(slide: Any, x: float, y: float, w: float, h: float, text: str, size_pt: float, color_hex: str, bold: bool, font_name: str, align: Any, helpers: dict[str, Any]) -> Any:
    """添加无边框、零阴影原生文本框。"""
    from pptx.util import Inches

    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.02)
    tf.margin_right = Inches(0.02)
    tf.margin_top = Inches(0.01)
    tf.margin_bottom = Inches(0.01)
    p = tf.paragraphs[0]
    p.alignment = align
    r = p.add_run()
    r.text = _sanitize_xml(text)
    _style_run(helpers, r, size_pt, color_hex, bold, font_name)
    _clear_shadow(helpers, tb)
    return tb


def add_v33_native_chart(
    kind: str,
    slide: Any,
    spec: dict[str, Any],
    tok: dict[str, Any],
    x: float,
    y: float,
    w: float,
    h: float,
    px: float,
    py: float,
    font_name: str,
    helpers: dict[str, Any],
) -> list[Any]:
    """向 PPTX 幻灯片写入原生可编辑双轴组合图或热力评分矩阵对象。"""
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
    from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
    from pptx.util import Inches, Pt

    _ = (px, py)  # 保留参数签名以兼容宿主调用约定
    validate_v33_chart_spec(spec)
    if kind not in EXTRA_ADV_CHART_KINDS:
        raise ValueError(f"不支持的图表类型：{kind}")
    pal = _extract_palette(tok, spec)
    created: list[Any] = []

    def _rgb(h_code: str) -> RGBColor:
        rr, gg, bb = _hex_to_rgb(h_code)
        return RGBColor(rr, gg, bb)

    if kind == "combo":
        # 底板卡片（零阴影）
        bg = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
        bg.fill.solid()
        bg.fill.fore_color.rgb = _rgb(pal["surface"])
        bg.line.color.rgb = _rgb(pal["hairline"])
        bg.line.width = Pt(0.8)
        _clear_shadow(helpers, bg)
        created.append(bg)

        title = _sanitize_xml(spec.get("title") or "双轴组合分析")
        cats = [_sanitize_xml(c) for c in spec["categories"]]
        bar_ser = spec["bar_series"]
        line_ser = spec["line_series"]
        b_name = _sanitize_xml(bar_ser["name"])
        l_name = _sanitize_xml(line_ser["name"])
        b_unit = _sanitize_xml(bar_ser.get("unit") or "")
        l_unit = _sanitize_xml(line_ser.get("unit") or "")
        b_vals = [float(v) for v in bar_ser["values"]]
        l_vals = [float(v) for v in line_ser["values"]]

        # 顶栏图题与图例（>= 14pt）
        created.append(_add_textbox(slide, x + 0.30, y + 0.16, w * 0.56, 0.42, title, 18.0, pal["ink"], True, font_name, PP_ALIGN.LEFT, helpers))

        leg_x = x + w - 2.95
        b_sw = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(leg_x), Inches(y + 0.28), Inches(0.18), Inches(0.18))
        b_sw.fill.solid()
        b_sw.fill.fore_color.rgb = _rgb(pal["bar_color"])
        b_sw.line.fill.background()
        _clear_shadow(helpers, b_sw)
        created.append(b_sw)
        created.append(_add_textbox(slide, leg_x + 0.22, y + 0.20, 1.15, 0.32, b_name, 14.0, pal["muted"], False, font_name, PP_ALIGN.LEFT, helpers))

        l_sw = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(leg_x + 1.42), Inches(y + 0.29), Inches(0.16), Inches(0.16))
        l_sw.fill.solid()
        l_sw.fill.fore_color.rgb = _rgb(pal["line_color"])
        l_sw.line.color.rgb = _rgb(pal["surface"])
        l_sw.line.width = Pt(1.2)
        _clear_shadow(helpers, l_sw)
        created.append(l_sw)
        created.append(_add_textbox(slide, leg_x + 1.62, y + 0.20, 1.15, 0.32, l_name, 14.0, pal["muted"], False, font_name, PP_ALIGN.LEFT, helpers))

        # 绘图区坐标：柱体量程留足上方空间，折线量程适度抬升，配合“柱值居柱内 + 折线值居点上”实现物理零压字
        plot_x = x + 0.92
        plot_y = y + 0.85
        plot_w = max(1.5, w - 1.84)
        plot_h = max(1.2, h - 1.55)
        b_max = _nice_max(max(max(b_vals), 0.0) * 1.42)
        l_min = min(l_vals)
        l_low = 0.0 if l_min >= 0 else l_min * 1.15
        l_high = _nice_max(max(max(l_vals), 0.0) * 1.18)
        if l_high <= l_low:
            l_high = l_low + 10.0

        # 左右双轴刻度与极淡水平网格线
        for i in range(5):
            ratio = i / 4.0
            gy = plot_y + plot_h * (1.0 - ratio)
            conn = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(plot_x), Inches(gy), Inches(plot_x + plot_w), Inches(gy))
            conn.line.color.rgb = _rgb(pal["hairline"])
            conn.line.width = Pt(0.6)
            _clear_shadow(helpers, conn)
            created.append(conn)
            created.append(_add_textbox(slide, x + 0.08, gy - 0.16, 0.78, 0.30, _fmt_num(b_max * ratio, unit=b_unit), 14.0, pal["muted"], False, font_name, PP_ALIGN.RIGHT, helpers))
            created.append(_add_textbox(slide, plot_x + plot_w + 0.06, gy - 0.16, 0.78, 0.30, _fmt_num(l_low + (l_high - l_low) * ratio, unit=l_unit), 14.0, pal["line_label_color"], False, font_name, PP_ALIGN.LEFT, helpers))

        n = len(cats)
        step = plot_w / n
        bar_w = min(0.72, step * 0.52)
        # 保障柱体内部数据标签 WCAG 对比度 >= 4.8:1（深底或中灰蓝柱自动加深柱色配纯白字）
        eff_bar_color = pal["bar_color"]
        bar_ink = _pick_readable_ink(eff_bar_color, pal["ink"], _LIGHT_INK_FALLBACK)
        if _contrast_ratio(eff_bar_color, bar_ink) < 4.8:
            c_w = _contrast_ratio(eff_bar_color, "FFFFFF")
            c_b = _contrast_ratio(eff_bar_color, "141414")
            if c_b >= 4.8:
                bar_ink = "141414"
            elif c_w >= 4.8:
                bar_ink = "FFFFFF"
            else:
                eff_bar_color = _lerp_hex(eff_bar_color, "102338", 0.42)
                bar_ink = "FFFFFF"
        line_pts: list[tuple[float, float]] = []
        bar_tops: list[float] = []

        for idx, cat in enumerate(cats):
            cx = plot_x + step * (idx + 0.5)
            bh = max(0.05, (max(0.0, b_vals[idx]) / b_max) * plot_h) if b_max > 0 else 0.05
            by = plot_y + plot_h - bh
            bar_tops.append(by)

            bar = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(cx - bar_w / 2.0), Inches(by), Inches(bar_w), Inches(bh))
            bar.fill.solid()
            bar.fill.fore_color.rgb = _rgb(eff_bar_color)
            bar.line.fill.background()
            _clear_shadow(helpers, bar)
            created.append(bar)

            # 柱值优先嵌入柱体中上部（宽度严格限在柱内，防止跨柱采样误报并保持视觉居中）
            if bh >= 0.44:
                b_lbl_y = by + min(0.14, max(0.06, (bh - 0.28) * 0.35))
                b_lbl_col = bar_ink
                b_lbl_w = max(0.36, bar_w * 0.94)
            else:
                b_lbl_y = by - 0.30
                b_lbl_col = pal["ink"]
                b_lbl_w = step * 0.90
            created.append(_add_textbox(slide, cx - b_lbl_w / 2.0, b_lbl_y, b_lbl_w, 0.28, _fmt_num(b_vals[idx], unit=b_unit), 14.0, b_lbl_col, True, font_name, PP_ALIGN.CENTER, helpers))
            created.append(_add_textbox(slide, cx - step * 0.48, plot_y + plot_h + 0.08, step * 0.96, 0.32, cat, 14.0, pal["ink"], False, font_name, PP_ALIGN.CENTER, helpers))

            ly = plot_y + plot_h * (1.0 - (l_vals[idx] - l_low) / (l_high - l_low))
            line_pts.append((cx, ly))

        # 折线连接器
        for idx in range(len(line_pts) - 1):
            x1, y1 = line_pts[idx]
            x2, y2 = line_pts[idx + 1]
            seg = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
            seg.line.color.rgb = _rgb(pal["line_color"])
            seg.line.width = Pt(2.6)
            _clear_shadow(helpers, seg)
            created.append(seg)

        # 铆钉数据点与统一置点上方的实底胶囊标签（与柱内数值物理分层零重叠）
        for idx, (lx, ly) in enumerate(line_pts):
            dot = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(lx - 0.08), Inches(ly - 0.08), Inches(0.16), Inches(0.16))
            dot.fill.solid()
            dot.fill.fore_color.rgb = _rgb(pal["line_color"])
            dot.line.color.rgb = _rgb(pal["surface"])
            dot.line.width = Pt(1.8)
            _clear_shadow(helpers, dot)
            created.append(dot)

            lbl_y = max(plot_y - 0.14, ly - 0.42)
            pill_w = min(step * 0.72, max(0.84, len(_fmt_num(l_vals[idx], unit=l_unit)) * 0.135 + 0.24))
            pill_h = 0.30
            lbl_tb = _add_textbox(
                slide, lx - pill_w / 2.0, lbl_y, pill_w, pill_h,
                _fmt_num(l_vals[idx], unit=l_unit), 14.0, pal["line_label_color"], True, font_name, PP_ALIGN.CENTER, helpers,
            )
            lbl_tb.fill.solid()
            lbl_tb.fill.fore_color.rgb = _rgb(pal["surface"])
            lbl_tb.line.color.rgb = _rgb(pal["line_color"])
            lbl_tb.line.width = Pt(0.75)
            created.append(lbl_tb)
        return created

    # heatmap: 统一圆角底板（四边对称留白） + 顶部图题 + 原生可编辑表格矩阵（禁 PowerPoint 默认条纹干扰）
    from pptx.oxml.ns import qn

    bg = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    bg.fill.solid()
    bg.fill.fore_color.rgb = _rgb(pal["surface"])
    bg.line.color.rgb = _rgb(pal["hairline"])
    bg.line.width = Pt(0.8)
    _clear_shadow(helpers, bg)
    created.append(bg)

    pad_x = 0.26
    pad_t = 0.18
    pad_b = 0.24
    title = _sanitize_xml(spec.get("title") or "热力评分矩阵")
    rows = [_sanitize_xml(r) for r in spec["rows"]]
    cols = [_sanitize_xml(c) for c in spec["cols"]]
    vals = [[float(v) for v in row] for row in spec["values"]]
    unit = _sanitize_xml(spec.get("unit") or "")
    value_fmt = spec.get("value_fmt")

    flat = [v for row in vals for v in row]
    v_min = float(spec["min_val"]) if spec.get("min_val") is not None else min(flat)
    v_max = float(spec["max_val"]) if spec.get("max_val") is not None else max(flat)
    span = (v_max - v_min) if v_max > v_min else 1.0

    header_h = 0.44
    created.append(_add_textbox(slide, x + pad_x, y + pad_t, max(2.0, w - pad_x * 2 - 2.25), header_h, title, 18.0, pal["ink"], True, font_name, PP_ALIGN.LEFT, helpers))

    # 若当前主题强调色本身接近中性灰（如 matte-graphite 冷银），自动切换出版级低饱和蓝青色阶提升梯度辨识度
    is_dark_hm = _relative_luminance(pal["surface"]) < 0.25
    ar, ag, ab = _hex_to_rgb(pal["accent"])
    hm_low_hex = pal["surface"]
    if (max(ar, ag, ab) - min(ar, ag, ab)) < 38:
        hm_low_hex = "1E2631" if is_dark_hm else "EEF3F8"
        hm_high_hex = "3E7CB1" if is_dark_hm else "1D4E89"
    else:
        hm_high_hex = pal["accent"]

    # 顶栏右侧精炼 5 阶热力色带图例（低 → 高）
    cb_x = x + w - pad_x - 2.15
    cb_y = y + pad_t + 0.08
    created.append(_add_textbox(slide, cb_x - 0.50, cb_y - 0.05, 0.48, 0.26, _fmt_num(v_min, value_fmt, unit), 14.0, pal["muted"], False, font_name, PP_ALIGN.RIGHT, helpers))
    for k in range(5):
        sw = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(cb_x + k * 0.22), Inches(cb_y + 0.02), Inches(0.20), Inches(0.16))
        sw.fill.solid()
        sw.fill.fore_color.rgb = _rgb(_lerp_hex(hm_low_hex, hm_high_hex, 0.10 + 0.86 * (k / 4.0)))
        sw.line.fill.background()
        _clear_shadow(helpers, sw)
        created.append(sw)
    created.append(_add_textbox(slide, cb_x + 1.14, cb_y - 0.05, 0.72, 0.26, _fmt_num(v_max, value_fmt, unit), 14.0, pal["muted"], False, font_name, PP_ALIGN.LEFT, helpers))

    tbl_shape = slide.shapes.add_table(
        len(rows) + 1,
        len(cols) + 1,
        Inches(x + pad_x),
        Inches(y + pad_t + header_h + 0.08),
        Inches(max(1.5, w - pad_x * 2)),
        Inches(max(1.2, h - pad_t - header_h - 0.08 - pad_b)),
    )
    tbl = tbl_shape.table
    # 彻底关闭 PowerPoint 默认条纹/首行样式，防止 Medium Style 2 覆盖单元格字色或底色
    tbl.first_row = False
    tbl.horz_banding = False
    tbl.first_col = False
    tbl.vert_banding = False
    tbl_pr = tbl._tbl.find(qn("a:tblPr"))
    if tbl_pr is not None:
        style_el = tbl_pr.find(qn("a:tableStyleId"))
        if style_el is not None:
            tbl_pr.remove(style_el)
    _clear_shadow(helpers, tbl_shape)
    created.append(tbl_shape)

    # 设定左上角与列标签表头
    corner = tbl.cell(0, 0)
    corner.fill.solid()
    corner.fill.fore_color.rgb = _rgb(pal["surface"])
    corner.vertical_anchor = MSO_ANCHOR.MIDDLE
    cp = corner.text_frame.paragraphs[0]
    cp.alignment = PP_ALIGN.CENTER
    cr = cp.add_run()
    cr.text = ""
    _style_run(helpers, cr, 14.0, pal["muted"], False, font_name)

    for c_i, col_label in enumerate(cols, start=1):
        cell = tbl.cell(0, c_i)
        cell.fill.solid()
        cell.fill.fore_color.rgb = _rgb(pal["surface"])
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = col_label
        _style_run(helpers, r, 14.0, pal["ink"], True, font_name)

    # 填充行标签与热力数据格
    for r_i, row_label in enumerate(rows):
        rcell = tbl.cell(r_i + 1, 0)
        rcell.fill.solid()
        rcell.fill.fore_color.rgb = _rgb(pal["surface"])
        rcell.vertical_anchor = MSO_ANCHOR.MIDDLE
        rp = rcell.text_frame.paragraphs[0]
        rp.alignment = PP_ALIGN.RIGHT
        rr = rp.add_run()
        rr.text = row_label
        _style_run(helpers, rr, 14.0, pal["ink"], True, font_name)

        for c_i in range(len(cols)):
            val = vals[r_i][c_i]
            t = max(0.0, min(1.0, (val - v_min) / span))
            fill_hex = _lerp_hex(hm_low_hex, hm_high_hex, 0.10 + 0.86 * t)
            ink_hex = _pick_readable_ink(fill_hex, pal["ink"], _LIGHT_INK_FALLBACK)

            cell = tbl.cell(r_i + 1, c_i + 1)
            cell.fill.solid()
            cell.fill.fore_color.rgb = _rgb(fill_hex)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            r = p.add_run()
            r.text = _fmt_num(val, value_fmt, unit)
            _style_run(helpers, r, 14.0, ink_hex, True, font_name)

    return created
