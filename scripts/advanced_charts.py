"""出版级高阶原生图表引擎（斜坡图 Slope / 哑铃图 Dumbbell / 瀑布桥图 Waterfall / 小多图 Small Multiples）与终点直标防碰撞算法。

设计原则：
1. 规格校验、直标防碰撞、HTML 槽位注入与离线网页 SVG 预览 100% 纯 Python 标准库（兼容 python -S）；
2. 全部输出经 XML 1.0 控制字符清洗 + HTML/XML 实体转义，杜绝 SVG XSS；
3. PPTX 侧延迟导入 python-pptx，清除默认阴影、锁定 <a:ea> 中文字体、保证 >=14pt 且零重叠。
"""
from __future__ import annotations

from html import escape
import math
import re
from typing import Any

from _html_slots import apply_replacements, render_slot_replacement, scan_attr_slots

from _adv_charts_v33 import (
    EXTRA_ADV_CHART_KINDS,
    add_v33_native_chart,
    render_v33_chart_svg,
    validate_v33_chart_spec,
)
from _adv_charts_v43 import (
    V43_ADV_CHART_KINDS,
    add_v43_native_chart,
    render_v43_chart_svg,
    validate_v43_chart_spec,
)
from _adv_charts_v47 import (
    V47_ADV_CHART_KINDS,
    add_v47_native_chart,
    render_v47_chart_svg,
    validate_v47_chart_spec,
)

ADVANCED_CHART_KINDS: tuple[str, ...] = (
    "slope",
    "dumbbell",
    "waterfall",
    "small_multiples",
    *EXTRA_ADV_CHART_KINDS,
    *V43_ADV_CHART_KINDS,
    *V47_ADV_CHART_KINDS,
)
_ADV_KIND_SET: frozenset[str] = frozenset(ADVANCED_CHART_KINDS)
_XML_CTRL_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")

_LIGHT_TOK = {
    "surface": "FFFFFF",
    "surface_alt": "F4F1EA",
    "ink": "181615",
    "muted": "57534E",
    "accent": "B84A27",
    "accent_text": "9A3412",
    "hairline": "D6D1C7",
    "pos": "1F5E51",
    "neg": "A63229",
    "total": "234B8E",
}
_DARK_TOK = {
    "surface": "1F1D1B",
    "surface_alt": "292623",
    "ink": "F4EFE6",
    "muted": "C4BEB4",
    "accent": "E07A52",
    "accent_text": "F09A74",
    "hairline": "423D38",
    "pos": "34A88F",
    "neg": "E0665E",
    "total": "6E9CE0",
}


def _clean_text(raw: Any) -> str:
    return _XML_CTRL_RE.sub("", str(raw if raw is not None else ""))


def _esc(raw: Any) -> str:
    return escape(_clean_text(raw), quote=True)


def _hex(raw: str | None, fallback: str) -> str:
    s = str(raw or "").strip().lstrip("#")
    return s.upper() if re.fullmatch(r"[0-9A-Fa-f]{6}", s) else fallback


def _hex_luma(raw: str | None) -> float:
    h = _hex(raw, "F6F2EA")
    r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
    return (0.2126 * r + 0.7152 * g + 0.0722 * b) / 255.0


def _require_finite_num(val: Any, label: str) -> float:
    if isinstance(val, bool) or not isinstance(val, (int, float)) or not math.isfinite(float(val)):
        raise ValueError(f"{label} 必须为有限数字（收到 {val!r}）。")
    return float(val)


def _finite_float(val: Any, default: float = 0.0) -> float:
    if isinstance(val, bool) or val is None:
        return default
    try:
        f = float(val)
        return f if math.isfinite(f) else default
    except (TypeError, ValueError):
        return default


def _resolve_tokens(palette: dict[str, Any] | None, spec: dict[str, Any]) -> dict[str, Any]:
    pol = str((palette or {}).get("polarity") or spec.get("polarity") or "light").strip().lower()
    tok: dict[str, Any] = dict(_DARK_TOK if pol == "dark" else _LIGHT_TOK)
    tok["bg"] = "151311" if pol == "dark" else "F6F2EA"
    tok["series"] = [tok["total"], tok["accent"], tok["pos"], tok["neg"]]
    if isinstance(palette, dict):
        surf = palette.get("surfaces") or {}
        sem = palette.get("semantic") or {}
        series = list(palette.get("chart_series") or ())
        tok["bg"] = _hex(palette.get("bg") or surf.get("canvas"), tok["bg"])
        tok["surface"] = _hex(surf.get("surface_2") or surf.get("surface_1"), tok["surface"])
        tok["surface_alt"] = _hex(surf.get("surface_3") or surf.get("surface_1"), tok["surface_alt"])
        tok["ink"] = _hex(sem.get("text_primary"), tok["ink"])
        tok["muted"] = _hex(sem.get("text_secondary"), tok["muted"])
        tok["accent"] = _hex(sem.get("accent_fill") or palette.get("accent"), tok["accent"])
        tok["accent_text"] = _hex(sem.get("accent_text") or tok["accent"], tok["accent_text"])
        tok["hairline"] = _hex(sem.get("gridline") or sem.get("border_subtle"), tok["hairline"])
        if len(series) >= 3:
            tok["total"] = _hex(series[2], tok["total"])
            tok["series"] = [_hex(s, tok["total"]) for s in series[:6]]
    return tok


def _fmt_num(val: float, unit: str = "") -> str:
    clean_u = _clean_text(unit)
    s = f"{int(round(val))}" if abs(val - round(val)) < 1e-6 else f"{val:.1f}"
    return f"{s}{clean_u}" if clean_u else s


def resolve_direct_label_positions(
    targets: list[float],
    *,
    min_gap: float = 28.0,
    y_min: float = 0.0,
    y_max: float = 1000.0,
) -> list[float]:
    """确定性终点直标垂直防碰撞算法：保持原始索引顺序，确保任意两标签间距 >= min_gap 且不越界。"""
    if not targets:
        return []
    n = len(targets)
    gap = max(1.0, _finite_float(min_gap, 28.0))
    lo = _finite_float(y_min, 0.0)
    hi = _finite_float(y_max, lo + gap * max(1, n))
    if hi < lo:
        lo, hi = hi, lo
    eff_gap = min(gap, (hi - lo) / max(1, n - 1)) if n > 1 else 0.0

    indexed = [(idx, max(lo, min(hi, _finite_float(v, lo)))) for idx, v in enumerate(targets)]
    indexed.sort(key=lambda item: (item[1], item[0]))
    ys = [item[1] for item in indexed]

    for i in range(1, n):
        if ys[i] < ys[i - 1] + eff_gap:
            ys[i] = ys[i - 1] + eff_gap
    if ys[-1] > hi:
        ys[-1] = hi
        for i in range(n - 2, -1, -1):
            if ys[i] > ys[i + 1] - eff_gap:
                ys[i] = ys[i + 1] - eff_gap
    if ys[0] < lo:
        ys[0] = lo
        for i in range(1, n):
            ys[i] = min(hi, max(ys[i], ys[i - 1] + eff_gap))

    result = [0.0] * n
    for (orig_idx, _), final_y in zip(indexed, ys):
        result[orig_idx] = round(final_y, 2)
    return result


def validate_advanced_chart_spec(spec: dict[str, Any]) -> dict[str, Any]:
    """严格校验高阶出版图表规格：拦截非有限数值、布尔误传、非法 box 与畸形条目。"""
    if not isinstance(spec, dict):
        raise ValueError("advanced chart 条目必须为字典。")
    cid = _clean_text(spec.get("id")).strip()
    if not cid:
        raise ValueError("高阶图表缺少 id。")
    kind = str(spec.get("type") or spec.get("kind") or "").strip().lower()
    if kind not in _ADV_KIND_SET:
        raise ValueError(f"高阶图表 {cid} 类型不支持：{kind}（可选：{', '.join(ADVANCED_CHART_KINDS)}）")

    box = spec.get("box")
    if box is not None:
        if not isinstance(box, (list, tuple)) or len(box) != 4:
            raise ValueError(f"高阶图表 {cid} 的 box 应为 4 个有限数字。")
        bx, by, bw, bh = (_require_finite_num(v, f"高阶图表 {cid} box") for v in box)
        if bw < 160.0 or bh < 120.0:
            raise ValueError(f"高阶图表 {cid} 区域过小：{box}")

    if kind == "slope":
        series = spec.get("series")
        if not isinstance(series, list) or not (1 <= len(series) <= 10):
            raise ValueError(f"斜坡图 {cid} 需要 1–10 条 series。")
        for idx, row in enumerate(series):
            if not isinstance(row, dict) or "start" not in row or "end" not in row:
                raise ValueError(f"斜坡图 {cid} 第 {idx+1} 条 series 须包含 start/end。")
            _require_finite_num(row["start"], f"斜坡图 {cid} series[{idx}].start")
            _require_finite_num(row["end"], f"斜坡图 {cid} series[{idx}].end")
    elif kind == "dumbbell":
        items = spec.get("items")
        if not isinstance(items, list) or not (1 <= len(items) <= 10):
            raise ValueError(f"哑铃图 {cid} 需要 1–10 条 items。")
        for idx, row in enumerate(items):
            if not isinstance(row, dict) or "start" not in row or "end" not in row:
                raise ValueError(f"哑铃图 {cid} 第 {idx+1} 项须包含 start/end。")
            _require_finite_num(row["start"], f"哑铃图 {cid} items[{idx}].start")
            _require_finite_num(row["end"], f"哑铃图 {cid} items[{idx}].end")
    elif kind == "waterfall":
        items = spec.get("items")
        if not isinstance(items, list) or not (2 <= len(items) <= 12):
            raise ValueError(f"瀑布图 {cid} 需要 2–12 个阶段条目。")
        for idx, row in enumerate(items):
            if not isinstance(row, dict):
                raise ValueError(f"瀑布图 {cid} 第 {idx+1} 项必须为字典。")
            rk = str(row.get("kind") or ("start" if idx == 0 else "delta")).strip().lower()
            if rk != "total" or (row.get("value") is not None):
                _require_finite_num(row.get("value"), f"瀑布图 {cid} items[{idx}].value")
    elif kind == "small_multiples":
        panels = spec.get("panels")
        if not isinstance(panels, list) or not (2 <= len(panels) <= 9):
            raise ValueError(f"小多图 {cid} 需要 2–9 个子面板 panels。")
        cols = spec.get("cols")
        if cols is not None and (isinstance(cols, bool) or not isinstance(cols, int) or cols < 1):
            raise ValueError(f"小多图 {cid} 的 cols 须为正整数。")
        for idx, p in enumerate(panels):
            if not isinstance(p, dict) or not isinstance(p.get("values"), list) or len(p["values"]) < 2:
                raise ValueError(f"小多图 {cid} 第 {idx+1} 个 panel 须包含 >=2 个数值。")
            for j, v in enumerate(p["values"]):
                _require_finite_num(v, f"小多图 {cid} panels[{idx}].values[{j}]")
    elif kind in EXTRA_ADV_CHART_KINDS:
        validate_v33_chart_spec(spec)
    elif kind in V43_ADV_CHART_KINDS:
        validate_v43_chart_spec(spec)
    elif kind in V47_ADV_CHART_KINDS:
        validate_v47_chart_spec(spec)
    return spec


def _scale_range(vals: list[float], *, include_zero: bool = False) -> tuple[float, float]:
    clean = [_finite_float(v, 0.0) for v in vals] or [0.0, 1.0]
    lo, hi = min(clean), max(clean)
    if include_zero:
        lo, hi = min(0.0, lo), max(0.0, hi)
    if abs(hi - lo) < 1e-9:
        lo -= 1.0
        hi += 1.0
    pad = (hi - lo) * 0.08
    return lo - (0.0 if include_zero and lo == 0.0 else pad), hi + pad


def _compute_waterfall_bars(items: list[dict[str, Any]]) -> list[dict[str, Any]]:
    bars: list[dict[str, Any]] = []
    running = 0.0
    for idx, it in enumerate(items):
        kind = str(it.get("kind") or ("start" if idx == 0 else "delta")).strip().lower()
        if kind == "total" and it.get("value") is None:
            start, end = 0.0, running
        else:
            val = _require_finite_num(it.get("value"), f"waterfall[{idx}].value")
            if kind == "start":
                start, end = 0.0, val
                running = val
            elif kind == "total":
                start, end = 0.0, val
                running = val
            else:
                start, end = running, running + val
                running = end
        bars.append({
            "label": _clean_text(it.get("label") or f"项{idx + 1}"),
            "kind": kind,
            "value": end - start if kind == "delta" else end,
            "start": start,
            "end": end,
        })
    return bars


def render_advanced_chart_svg(
    spec: dict[str, Any],
    *,
    palette: dict[str, Any] | None = None,
    width: float = 920.0,
    height: float = 520.0,
) -> str:
    """生成高阶出版图表的纯标准库、严格转义矢量 SVG 预览（用于 deck.html）。"""
    validate_advanced_chart_spec(spec)
    tok = _resolve_tokens(palette, spec)
    kind = str(spec.get("type") or spec.get("kind")).strip().lower()
    if kind in EXTRA_ADV_CHART_KINDS:
        return render_v33_chart_svg(spec, tok, width=max(320.0, float(width)), height=max(220.0, float(height)))
    if kind in V43_ADV_CHART_KINDS:
        return render_v43_chart_svg(spec, tok, width=max(320.0, float(width)), height=max(220.0, float(height)))
    if kind in V47_ADV_CHART_KINDS:
        return render_v47_chart_svg(spec, tok, width=max(320.0, float(width)), height=max(220.0, float(height)))
    unit = _clean_text(spec.get("unit") or "")
    title = _clean_text(spec.get("title") or "").strip()
    w, h = max(320.0, float(width)), max(220.0, float(height))
    parts: list[str] = [
        f'<rect x="0" y="0" width="{w:.1f}" height="{h:.1f}" rx="8" fill="#{tok["surface"]}" stroke="#{tok["hairline"]}" stroke-width="1"/>'
    ]
    top_y = 24.0
    if title:
        parts.append(f'<text x="28" y="42" fill="#{tok["ink"]}" font-size="22" font-weight="700">{_esc(title)}</text>')
        top_y = 66.0

    if kind == "slope":
        periods = spec.get("periods") or ["期初", "期末"]
        p0, p1 = _clean_text(periods[0]), _clean_text(periods[1] if len(periods) > 1 else "期末")
        series = spec["series"]
        vals = [float(s["start"]) for s in series] + [float(s["end"]) for s in series]
        v_min, v_max = _scale_range(vals)
        x_left, x_right = w * 0.30, w * 0.70
        y_top, y_bot = top_y + 36.0, h - 36.0
        parts.append(f'<line x1="{x_left:.1f}" y1="{y_top:.1f}" x2="{x_left:.1f}" y2="{y_bot:.1f}" stroke="#{tok["hairline"]}" stroke-width="1.5"/>')
        parts.append(f'<line x1="{x_right:.1f}" y1="{y_top:.1f}" x2="{x_right:.1f}" y2="{y_bot:.1f}" stroke="#{tok["hairline"]}" stroke-width="1.5"/>')
        parts.append(f'<text x="{x_left:.1f}" y="{y_top - 12:.1f}" text-anchor="middle" fill="#{tok["muted"]}" font-size="16" font-weight="700">{_esc(p0)}</text>')
        parts.append(f'<text x="{x_right:.1f}" y="{y_top - 12:.1f}" text-anchor="middle" fill="#{tok["muted"]}" font-size="16" font-weight="700">{_esc(p1)}</text>')

        def _sy(v: float) -> float:
            return y_bot - ((v - v_min) / (v_max - v_min)) * (y_bot - y_top)

        raw_ly = [_sy(float(s["start"])) for s in series]
        raw_ry = [_sy(float(s["end"])) for s in series]
        adj_ly = resolve_direct_label_positions(raw_ly, min_gap=24.0, y_min=y_top, y_max=y_bot)
        adj_ry = resolve_direct_label_positions(raw_ry, min_gap=24.0, y_min=y_top, y_max=y_bot)

        for idx, row in enumerate(series):
            hl = bool(row.get("highlight"))
            col = tok["accent"] if hl else tok["muted"]
            sw = 3.2 if hl else 1.8
            y0, y1 = raw_ly[idx], raw_ry[idx]
            parts.append(f'<line x1="{x_left:.1f}" y1="{y0:.1f}" x2="{x_right:.1f}" y2="{y1:.1f}" stroke="#{col}" stroke-width="{sw}"/>')
            parts.append(f'<circle cx="{x_left:.1f}" cy="{y0:.1f}" r="5.5" fill="#{col}"/>')
            parts.append(f'<circle cx="{x_right:.1f}" cy="{y1:.1f}" r="5.5" fill="#{col}"/>')
            lbl = _clean_text(row.get("name") or f"S{idx + 1}")
            v0_txt = _esc(_fmt_num(float(row["start"]), unit))
            v1_txt = _esc(_fmt_num(float(row["end"]), unit))
            parts.append(
                f'<text x="{x_left - 14:.1f}" y="{adj_ly[idx] + 5:.1f}" text-anchor="end" fill="#{tok["ink"] if hl else tok["muted"]}" font-size="15" font-weight="{"700" if hl else "500"}">{_esc(lbl)} {v0_txt}</text>'
            )
            parts.append(
                f'<text x="{x_right + 14:.1f}" y="{adj_ry[idx] + 5:.1f}" text-anchor="start" fill="#{tok["ink"] if hl else tok["muted"]}" font-size="15" font-weight="{"700" if hl else "500"}">{v1_txt} {_esc(lbl)}</text>'
            )

    elif kind == "dumbbell":
        items = spec["items"]
        vals = [float(it["start"]) for it in items] + [float(it["end"]) for it in items]
        v_min, v_max = _scale_range(vals)
        x_l, x_r = w * 0.28, w * 0.80
        row_h = (h - top_y - 42.0) / max(1, len(items))
        s_lbl = _clean_text(spec.get("start_label") or "优化前")
        e_lbl = _clean_text(spec.get("end_label") or "优化后")
        is_dark_tok = _hex_luma(tok["bg"]) < 0.45
        base_dot = "727986" if is_dark_tok else "9A968E"
        leg2_x = x_l + max(130.0, len(s_lbl) * 18.0 + 48.0)
        parts.append(f'<circle cx="{x_l:.1f}" cy="{top_y + 10:.1f}" r="5.5" fill="#{base_dot}"/><text x="{x_l + 12:.1f}" y="{top_y + 15:.1f}" fill="#{tok["muted"]}" font-size="14">{_esc(s_lbl)}</text>')
        parts.append(f'<circle cx="{leg2_x:.1f}" cy="{top_y + 10:.1f}" r="6" fill="#{tok["accent"]}"/><text x="{leg2_x + 12:.1f}" y="{top_y + 15:.1f}" fill="#{tok["ink"]}" font-size="14" font-weight="700">{_esc(e_lbl)}</text>')

        def _sx(v: float) -> float:
            return x_l + ((v - v_min) / (v_max - v_min)) * (x_r - x_l)

        for idx, it in enumerate(items):
            cy = top_y + 42.0 + idx * row_h + row_h * 0.45
            v0, v1 = float(it["start"]), float(it["end"])
            px0, px1 = _sx(v0), _sx(v1)
            hl = bool(it.get("highlight"))
            row_lbl = _clean_text(it.get("label") or it.get("name") or "")
            parts.append(f'<line x1="{x_l:.1f}" y1="{cy:.1f}" x2="{x_r:.1f}" y2="{cy:.1f}" stroke="#{tok["hairline"]}" stroke-width="1" stroke-dasharray="4 4"/>')
            if abs(px1 - px0) > 1.0:
                parts.append(f'<line x1="{px0:.1f}" y1="{cy:.1f}" x2="{px1:.1f}" y2="{cy:.1f}" stroke="#{tok["accent"] if hl else tok["ink"]}" stroke-width="3.5"/>')
            parts.append(f'<circle cx="{px0:.1f}" cy="{cy:.1f}" r="6.5" fill="#{base_dot}"/>')
            parts.append(f'<circle cx="{px1:.1f}" cy="{cy:.1f}" r="8" fill="#{tok["accent"]}"/>')
            parts.append(f'<text x="{px0:.1f}" y="{cy - 14:.1f}" text-anchor="middle" fill="#{tok["muted"]}" font-size="14">{_esc(_fmt_num(v0))}</text>')
            parts.append(f'<text x="{px1:.1f}" y="{cy - 14:.1f}" text-anchor="middle" fill="#{tok["ink"]}" font-size="14" font-weight="700">{_esc(_fmt_num(v1))}</text>')
            parts.append(f'<text x="{x_l - 16:.1f}" y="{cy + 5:.1f}" text-anchor="end" fill="#{tok["ink"]}" font-size="15" font-weight="{"700" if hl else "500"}">{_esc(row_lbl)}</text>')
            delta = v1 - v0
            sign = "+" if delta > 0 else ""
            parts.append(f'<text x="{x_r + 14:.1f}" y="{cy + 5:.1f}" fill="#{tok["accent_text"] if hl else tok["accent"]}" font-size="14" font-weight="700">{_esc(sign + _fmt_num(delta, unit))}</text>')

    elif kind == "waterfall":
        bars = _compute_waterfall_bars(spec["items"])
        all_v = [0.0] + [b["start"] for b in bars] + [b["end"] for b in bars]
        v_min, v_max = _scale_range(all_v, include_zero=True)
        x_l, x_r = 56.0, w - 32.0
        y_top, y_bot = top_y + 28.0, h - 58.0

        def _wy(v: float) -> float:
            return y_bot - ((v - v_min) / (v_max - v_min)) * (y_bot - y_top)

        zero_y = _wy(0.0)
        parts.append(f'<line x1="{x_l:.1f}" y1="{zero_y:.1f}" x2="{x_r:.1f}" y2="{zero_y:.1f}" stroke="#{tok["ink"]}" stroke-width="1.2"/>')
        slot_w = (x_r - x_l) / max(1, len(bars))
        bar_w = slot_w * 0.56
        max_lbl_ch = max(3, int(slot_w / 15.0))
        for idx, b in enumerate(bars):
            bx = x_l + idx * slot_w + (slot_w - bar_w) / 2.0
            ya, yb = _wy(b["start"]), _wy(b["end"])
            top_b, bot_b = min(ya, yb), max(ya, yb)
            bh = max(3.0, bot_b - top_b)
            col = tok["total"] if b["kind"] in ("start", "total") else (tok["pos"] if b["value"] >= 0 else tok["neg"])
            parts.append(f'<rect x="{bx:.1f}" y="{top_b:.1f}" width="{bar_w:.1f}" height="{bh:.1f}" rx="3" fill="#{col}"/>')
            val_txt = (f"+{_fmt_num(b['value'], unit)}" if (b["kind"] == "delta" and b["value"] > 0) else _fmt_num(b["value"], unit))
            is_neg_bar = (b["kind"] == "delta" and b["value"] < 0) or (b["kind"] != "delta" and b["end"] < 0)
            val_y = (bot_b + 16.0) if (is_neg_bar and bot_b + 20.0 < y_bot) else max(top_y + 12.0, top_b - 8.0)
            parts.append(f'<text x="{bx + bar_w / 2:.1f}" y="{val_y:.1f}" text-anchor="middle" fill="#{tok["ink"]}" font-size="14" font-weight="700">{_esc(val_txt)}</text>')
            lbl_s = b["label"][:max_lbl_ch] + ("…" if len(b["label"]) > max_lbl_ch else "")
            parts.append(f'<text x="{bx + bar_w / 2:.1f}" y="{h - 20:.1f}" text-anchor="middle" fill="#{tok["muted"]}" font-size="14">{_esc(lbl_s)}</text>')
            if idx + 1 < len(bars):
                next_bx = x_l + (idx + 1) * slot_w + (slot_w - bar_w) / 2.0
                parts.append(f'<line x1="{bx + bar_w:.1f}" y1="{yb:.1f}" x2="{next_bx:.1f}" y2="{yb:.1f}" stroke="#{tok["hairline"]}" stroke-width="1" stroke-dasharray="3 3"/>')

    elif kind == "small_multiples":
        panels = spec["panels"]
        n = len(panels)
        cols = max(1, min(n, int(spec.get("cols") or (3 if n >= 3 else n))))
        rows = math.ceil(n / cols)
        all_v = [float(v) for p in panels for v in p["values"]]
        v_min, v_max = _scale_range(all_v)
        gap = 18.0
        pad_x, pad_b = 24.0, 22.0
        cw = (w - 2 * pad_x - gap * (cols - 1)) / cols
        ch = (h - top_y - pad_b - gap * (rows - 1)) / rows
        for idx, p in enumerate(panels):
            r_i, c_i = divmod(idx, cols)
            px0 = pad_x + c_i * (cw + gap)
            py0 = top_y + r_i * (ch + gap)
            hl = bool(p.get("highlight"))
            parts.append(f'<rect x="{px0:.1f}" y="{py0:.1f}" width="{cw:.1f}" height="{ch:.1f}" rx="6" fill="#{tok["surface_alt"]}" stroke="#{tok["accent"] if hl else tok["hairline"]}" stroke-width="{"2" if hl else "1"}"/>')
            parts.append(f'<text x="{px0 + 12:.1f}" y="{py0 + 24:.1f}" fill="#{tok["ink"]}" font-size="14" font-weight="700">{_esc(p.get("title") or f"组{idx+1}")}</text>')
            vals = [float(v) for v in p["values"]]
            ix0, ix1 = px0 + 14.0, px0 + cw - 14.0
            iy0, iy1 = py0 + 38.0, py0 + ch - 22.0
            pts: list[str] = []
            for j, v in enumerate(vals):
                xv = ix0 + (j / max(1, len(vals) - 1)) * (ix1 - ix0)
                yv = iy1 - ((v - v_min) / (v_max - v_min)) * (iy1 - iy0)
                pts.append(f"{xv:.1f},{yv:.1f}")
            col = tok["accent"] if hl else tok["total"]
            parts.append(f'<polyline fill="none" stroke="#{col}" stroke-width="2.6" points="{" ".join(pts)}"/>')
            last_x, last_y = pts[-1].split(",")
            parts.append(f'<circle cx="{last_x}" cy="{last_y}" r="4" fill="#{col}"/>')
            parts.append(f'<text x="{px0 + cw - 12:.1f}" y="{py0 + 24:.1f}" text-anchor="end" fill="#{col}" font-size="14" font-weight="700">{_esc(_fmt_num(vals[-1], unit))}</text>')

    return (
        f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {w:.0f} {h:.0f}" '
        f'style="width:100%;height:100%;display:block;" role="img" aria-label="{_esc(title or kind)}">'
        + "".join(parts)
        + "</svg>"
    )


def prepare_advanced_charts(
    source: str,
    meta: dict[str, Any],
    *,
    palette: dict[str, Any] | None = None,
    slide_palettes: dict[int, dict[str, Any]] | None = None,
) -> tuple[str, set[str]]:
    """向离线网页中空的 [data-yf-advanced-chart] 容器注入矢量 SVG 预览（安全展开自闭合标签）。"""
    charts: dict[str, dict[str, Any]] = {}
    pages: dict[str, int] = {}
    for page, slide in enumerate(meta.get("slides") or [], 1):
        for spec in slide.get("advanced_charts") or []:
            validate_advanced_chart_spec(spec)
            cid = str(spec["id"]).strip()
            if cid in charts:
                raise ValueError(f"高阶图表 id 重复：{cid}")
            charts[cid] = spec
            pages[cid] = page
    if not charts and "data-yf-advanced-chart" not in source.lower():
        return source, set()

    slots, slide_count = scan_attr_slots(source, ("data-yf-advanced-chart",))
    found: set[str] = set()
    changes: list[tuple[int, int, str]] = []
    for page, attrs, left, right, is_self_closing, tag in slots:
        page = page or (1 if not slide_count and len(meta.get("slides") or []) == 1 else 0)
        cid = str(attrs.get("data-yf-advanced-chart") or "").strip()
        if cid in found or pages.get(cid) != page:
            raise ValueError(f"第 {page} 页高阶图表 {cid} 重复、错页或未在清单登记。")
        found.add(cid)
        page_pal = (slide_palettes or {}).get(page) or palette
        svg = render_advanced_chart_svg(charts[cid], palette=page_pal)
        rep = render_slot_replacement(source, left, right, is_self_closing, tag, svg)
        if rep is not None:
            changes.append(rep)
    return apply_replacements(source, changes), found


def _clear_shadow(shape: Any) -> None:
    from lxml import etree

    shape.shadow.inherit = False
    sp_el = shape._element
    ns_p = "http://schemas.openxmlformats.org/presentationml/2006/main"
    ns_a = "http://schemas.openxmlformats.org/drawingml/2006/main"
    style = sp_el.find(f"{{{ns_p}}}style")
    if style is not None:
        eff_ref = style.find(f"{{{ns_a}}}effectRef")
        if eff_ref is not None:
            eff_ref.set("idx", "0")
    sp_pr = sp_el.spPr
    old_eff = sp_pr.find(f"{{{ns_a}}}effectLst")
    if old_eff is not None:
        sp_pr.remove(old_eff)
    etree.SubElement(sp_pr, f"{{{ns_a}}}effectLst")


def _set_run_style(run: Any, size_pt: float, color_hex: str, bold: bool = False, font_name: str = "Noto Sans SC") -> None:
    from lxml import etree
    from pptx.dml.color import RGBColor
    from pptx.oxml.ns import qn
    from pptx.util import Pt

    run.font.size = Pt(max(14.0, float(size_pt)))
    run.font.bold = bold
    run.font.name = font_name
    run.font.color.rgb = RGBColor.from_string(color_hex)
    rpr = run._r.get_or_add_rPr()
    ea = rpr.find(qn("a:ea"))
    if ea is None:
        ea = etree.SubElement(rpr, qn("a:ea"))
    ea.set("typeface", font_name)


def _add_tb(
    slide: Any, x: float, y: float, w: float, h: float, px: float, py: float, text: str,
    *, size_pt: float = 14.0, color_hex: str = "181615", bold: bool = False, align: str = "left",
    font_name: str = "Noto Sans SC", name: str = "adv-chart-txt",
) -> Any:
    from pptx.enum.text import MSO_ANCHOR, PP_ALIGN

    tb = slide.shapes.add_textbox(round(x * px), round(y * py), max(1, round(w * px)), max(1, round(h * py)))
    tb.name = name
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    p = tf.paragraphs[0]
    p.alignment = {"center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}.get(align, PP_ALIGN.LEFT)
    r = p.add_run()
    r.text = _clean_text(text)
    _set_run_style(r, size_pt, color_hex, bold=bold, font_name=font_name)
    return tb


def _add_line(
    slide: Any, x1: float, y1: float, x2: float, y2: float, px: float, py: float, color_hex: str,
    width_pt: float = 1.5, name: str = "adv-line", dashed: bool = False,
) -> Any:
    from pptx.dml.color import RGBColor
    from pptx.enum.dml import MSO_LINE_DASH_STYLE
    from pptx.enum.shapes import MSO_CONNECTOR
    from pptx.util import Pt

    conn = slide.shapes.add_connector(
        MSO_CONNECTOR.STRAIGHT,
        round(x1 * px), round(y1 * py), round(x2 * px), round(y2 * py),
    )
    conn.name = name
    conn.line.color.rgb = RGBColor.from_string(color_hex)
    conn.line.width = Pt(width_pt)
    if dashed:
        conn.line.dash_style = MSO_LINE_DASH_STYLE.DASH
    _clear_shadow(conn)
    return conn


def add_advanced_chart(
    slide: Any,
    spec: dict[str, Any],
    px: float,
    py: float,
    *,
    palette: dict[str, Any] | None = None,
) -> list[Any]:
    """在幻灯片写入 100% 原生可编辑高阶出版图表（清阴影、无重叠、<a:ea> 字体锁）。"""
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.util import Pt

    validate_advanced_chart_spec(spec)
    box = spec.get("box")
    if not isinstance(box, (list, tuple)) or len(box) != 4:
        raise ValueError(f"高阶图表 {spec['id']} 缺少合法 box 坐标。")
    x, y, w, h = (_require_finite_num(v, f"高阶图表 {spec['id']} box") for v in box)
    if w <= 0 or h <= 0:
        raise ValueError(f"高阶图表 {spec['id']} 宽高必须为正数。")

    tok = _resolve_tokens(palette, spec)
    kind = str(spec.get("type") or spec.get("kind")).strip().lower()
    unit = _clean_text(spec.get("unit") or "")
    font_name = _clean_text(spec.get("font") or "Noto Sans SC")
    cid = _clean_text(spec["id"])
    prefix = f"advchart-{cid}-"
    if kind in EXTRA_ADV_CHART_KINDS:
        # _adv_charts_v33 内部以英寸为坐标系并自带标题与图例，此处将 144 DPI 像素精确转为英寸
        return add_v33_native_chart(
            kind,
            slide,
            spec,
            tok,
            x * px / 914400.0,
            y * py / 914400.0,
            w * px / 914400.0,
            h * py / 914400.0,
            px,
            py,
            font_name,
            helpers={"clear_shadow": _clear_shadow, "set_run_style": _set_run_style},
        )
    if kind in V43_ADV_CHART_KINDS:
        return add_v43_native_chart(
            kind,
            slide,
            spec,
            tok,
            x * px / 914400.0,
            y * py / 914400.0,
            w * px / 914400.0,
            h * py / 914400.0,
            px,
            py,
            font_name,
            helpers={"clear_shadow": _clear_shadow, "set_run_style": _set_run_style},
        )
    if kind in V47_ADV_CHART_KINDS:
        return add_v47_native_chart(
            kind,
            slide,
            spec,
            tok,
            x * px / 914400.0,
            y * py / 914400.0,
            w * px / 914400.0,
            h * py / 914400.0,
            px,
            py,
            font_name,
            helpers={"clear_shadow": _clear_shadow, "set_run_style": _set_run_style},
        )
    created: list[Any] = []

    top_y = y
    title = _clean_text(spec.get("title") or "").strip()
    if title:
        created.append(_add_tb(slide, x, y, w, 40.0, px, py, title, size_pt=18.0, color_hex=tok["ink"], bold=True, font_name=font_name, name=f"{prefix}title"))
        top_y = y + 48.0

    if kind == "slope":
        periods = spec.get("periods") or ["期初", "期末"]
        p0, p1 = _clean_text(periods[0]), _clean_text(periods[1] if len(periods) > 1 else "期末")
        series = spec["series"]
        vals = [float(s["start"]) for s in series] + [float(s["end"]) for s in series]
        v_min, v_max = _scale_range(vals)
        xl, xr = x + w * 0.30, x + w * 0.70
        yt, yb = top_y + 38.0, y + h - 24.0
        created.append(_add_line(slide, xl, yt, xl, yb, px, py, tok["hairline"], 1.0, f"{prefix}axis-l"))
        created.append(_add_line(slide, xr, yt, xr, yb, px, py, tok["hairline"], 1.0, f"{prefix}axis-r"))
        created.append(_add_tb(slide, xl - 90, top_y, 180, 32, px, py, p0, size_pt=14.0, color_hex=tok["muted"], bold=True, align="center", font_name=font_name, name=f"{prefix}p0"))
        created.append(_add_tb(slide, xr - 90, top_y, 180, 32, px, py, p1, size_pt=14.0, color_hex=tok["muted"], bold=True, align="center", font_name=font_name, name=f"{prefix}p1"))

        def _sy(v: float) -> float:
            return yb - ((v - v_min) / (v_max - v_min)) * (yb - yt)

        raw_ly = [_sy(float(s["start"])) for s in series]
        raw_ry = [_sy(float(s["end"])) for s in series]
        adj_ly = resolve_direct_label_positions(raw_ly, min_gap=32.0, y_min=yt, y_max=yb)
        adj_ry = resolve_direct_label_positions(raw_ry, min_gap=32.0, y_min=yt, y_max=yb)
        for idx, row in enumerate(series):
            hl = bool(row.get("highlight"))
            col = tok["accent"] if hl else tok["muted"]
            y0, y1 = raw_ly[idx], raw_ry[idx]
            created.append(_add_line(slide, xl, y0, xr, y1, px, py, col, 2.5 if hl else 1.4, f"{prefix}seg-{idx}"))
            for dx, dy, suf in ((xl, y0, "l"), (xr, y1, "r")):
                dot = slide.shapes.add_shape(MSO_SHAPE.OVAL, round((dx - 6) * px), round((dy - 6) * py), max(1, round(12 * px)), max(1, round(12 * py)))
                dot.name = f"{prefix}dot-{idx}-{suf}"
                dot.fill.solid()
                dot.fill.fore_color.rgb = RGBColor.from_string(col)
                dot.line.fill.background()
                _clear_shadow(dot)
                created.append(dot)
            lbl = _clean_text(row.get("name") or f"S{idx + 1}")
            created.append(_add_tb(slide, x, adj_ly[idx] - 16, xl - x - 14, 32, px, py, f"{lbl} {_fmt_num(float(row['start']), unit)}", size_pt=14.0, color_hex=tok["ink"] if hl else tok["muted"], bold=hl, align="right", font_name=font_name, name=f"{prefix}lbl-l-{idx}"))
            created.append(_add_tb(slide, xr + 14, adj_ry[idx] - 16, x + w - xr - 14, 32, px, py, f"{_fmt_num(float(row['end']), unit)} {lbl}", size_pt=14.0, color_hex=tok["ink"] if hl else tok["muted"], bold=hl, align="left", font_name=font_name, name=f"{prefix}lbl-r-{idx}"))

    elif kind == "dumbbell":
        items = spec["items"]
        vals = [float(it["start"]) for it in items] + [float(it["end"]) for it in items]
        v_min, v_max = _scale_range(vals)
        xl, xr = x + w * 0.27, x + w * 0.81
        # 补齐 start_label / end_label 顶置图例（与 SVG 双端同步，基线暗灰 / 目标高亮主次分明）
        s_lbl = _clean_text(spec.get("start_label") or "优化前")
        e_lbl = _clean_text(spec.get("end_label") or "优化后")
        is_dark_tok = _hex_luma(tok["bg"]) < 0.45
        base_dot = "727986" if is_dark_tok else "9A968E"
        leg_y = top_y + 4.0
        for lx, col, txt_l, suf in ((xl, base_dot, s_lbl, "s"), (xl + 190.0, tok["accent"], e_lbl, "e")):
            ldot = slide.shapes.add_shape(MSO_SHAPE.OVAL, round(lx * px), round((leg_y + 8) * py), max(1, round(13 * px)), max(1, round(13 * py)))
            ldot.name = f"{prefix}leg-{suf}"
            ldot.fill.solid()
            ldot.fill.fore_color.rgb = RGBColor.from_string(col)
            ldot.line.fill.background()
            _clear_shadow(ldot)
            created.append(ldot)
            created.append(_add_tb(slide, lx + 20, leg_y, 160, 28, px, py, txt_l, size_pt=14.0, color_hex=tok["ink"] if suf == "e" else tok["muted"], bold=(suf == "e"), font_name=font_name, name=f"{prefix}leg-txt-{suf}"))
        body_top = top_y + 46.0
        row_h = max(36.0, (y + h - body_top - 8.0) / max(1, len(items)))

        def _sx(v: float) -> float:
            return xl + ((v - v_min) / (v_max - v_min)) * (xr - xl)

        for idx, it in enumerate(items):
            cy = body_top + idx * row_h + row_h * 0.56
            v0, v1 = float(it["start"]), float(it["end"])
            px0, px1 = _sx(v0), _sx(v1)
            hl = bool(it.get("highlight"))
            row_lbl = _clean_text(it.get("label") or it.get("name") or "")
            created.append(_add_line(slide, xl, cy, xr, cy, px, py, tok["hairline"], 0.75, f"{prefix}track-{idx}", dashed=True))
            if abs(px1 - px0) > 1.0:
                created.append(_add_line(slide, px0, cy, px1, cy, px, py, tok["accent"] if hl else tok["ink"], 2.8, f"{prefix}span-{idx}"))
            for dx, col, r_px, suf in ((px0, base_dot, 7.0, "s"), (px1, tok["accent"], 8.5, "e")):
                dot = slide.shapes.add_shape(MSO_SHAPE.OVAL, round((dx - r_px) * px), round((cy - r_px) * py), max(1, round(r_px * 2 * px)), max(1, round(r_px * 2 * py)))
                dot.name = f"{prefix}dot-{idx}-{suf}"
                dot.fill.solid()
                dot.fill.fore_color.rgb = RGBColor.from_string(col)
                dot.line.fill.background()
                _clear_shadow(dot)
                created.append(dot)
            # 端点上方起止分值直标（间距充足时双标）
            val_y = cy - 38.0
            created.append(_add_tb(slide, px0 - 34, val_y, 68, 28, px, py, _fmt_num(v0), size_pt=14.0, color_hex=tok["muted"], bold=False, align="center", font_name=font_name, name=f"{prefix}val-{idx}-s"))
            created.append(_add_tb(slide, px1 - 34, val_y, 68, 28, px, py, _fmt_num(v1), size_pt=14.0, color_hex=tok["ink"], bold=True, align="center", font_name=font_name, name=f"{prefix}val-{idx}-e"))
            lbl_h = min(32.0, row_h)
            created.append(_add_tb(slide, x, cy - lbl_h / 2, xl - x - 16, lbl_h, px, py, row_lbl, size_pt=14.0, color_hex=tok["ink"], bold=hl, align="right", font_name=font_name, name=f"{prefix}cat-{idx}"))
            delta = v1 - v0
            sign = "+" if delta > 0 else ""
            created.append(_add_tb(slide, xr + 14, cy - lbl_h / 2, x + w - xr - 14, lbl_h, px, py, f"{sign}{_fmt_num(delta, unit)}", size_pt=14.0, color_hex=tok["accent_text"] if hl else tok["accent"], bold=True, align="left", font_name=font_name, name=f"{prefix}delta-{idx}"))

    elif kind == "waterfall":
        bars = _compute_waterfall_bars(spec["items"])
        all_v = [0.0] + [b["start"] for b in bars] + [b["end"] for b in bars]
        v_min, v_max = _scale_range(all_v, include_zero=True)
        xl, xr = x + 24.0, x + w - 24.0
        yt, yb = top_y + 34.0, y + h - 50.0

        def _wy(v: float) -> float:
            return yb - ((v - v_min) / (v_max - v_min)) * (yb - yt)

        zero_y = _wy(0.0)
        created.append(_add_line(slide, xl, zero_y, xr, zero_y, px, py, tok["ink"], 1.0, f"{prefix}zero"))
        slot_w = (xr - xl) / max(1, len(bars))
        bar_w = slot_w * 0.56
        for idx, b in enumerate(bars):
            bx = xl + idx * slot_w + (slot_w - bar_w) / 2.0
            ya, yb_pt = _wy(b["start"]), _wy(b["end"])
            top_b, bot_b = min(ya, yb_pt), max(ya, yb_pt)
            bh = max(4.0, bot_b - top_b)
            col = tok["total"] if b["kind"] in ("start", "total") else (tok["pos"] if b["value"] >= 0 else tok["neg"])
            rect = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, round(bx * px), round(top_b * py), max(1, round(bar_w * px)), max(1, round(bh * py)))
            rect.name = f"{prefix}bar-{idx}"
            rect.fill.solid()
            rect.fill.fore_color.rgb = RGBColor.from_string(col)
            rect.line.fill.background()
            _clear_shadow(rect)
            created.append(rect)
            val_txt = (f"+{_fmt_num(b['value'], unit)}" if (b["kind"] == "delta" and b["value"] > 0) else _fmt_num(b["value"], unit))
            is_neg_bar = (b["kind"] == "delta" and b["value"] < 0) or (b["kind"] != "delta" and b["end"] < 0)
            val_top = (bot_b + 4.0) if (is_neg_bar and bot_b + 30.0 < yb) else max(top_y, top_b - 30.0)
            lbl_w = max(bar_w, slot_w - 6.0)
            lbl_x = bx + (bar_w - lbl_w) / 2.0
            created.append(_add_tb(slide, lbl_x, val_top, lbl_w, 26, px, py, val_txt, size_pt=14.0, color_hex=tok["ink"], bold=True, align="center", font_name=font_name, name=f"{prefix}val-{idx}"))
            created.append(_add_tb(slide, lbl_x, yb + 6, lbl_w, 40, px, py, b["label"], size_pt=14.0, color_hex=tok["muted"], align="center", font_name=font_name, name=f"{prefix}lbl-{idx}"))
            if idx + 1 < len(bars):
                next_bx = xl + (idx + 1) * slot_w + (slot_w - bar_w) / 2.0
                created.append(_add_line(slide, bx + bar_w, yb_pt, next_bx, yb_pt, px, py, tok["hairline"], 0.9, f"{prefix}bridge-{idx}", dashed=True))

    elif kind == "small_multiples":
        panels = spec["panels"]
        n = len(panels)
        cols = max(1, min(n, int(spec.get("cols") or (3 if n >= 3 else n))))
        rows = math.ceil(n / cols)
        all_v = [float(v) for p in panels for v in p["values"]]
        v_min, v_max = _scale_range(all_v)
        gap = 18.0
        cw = (w - gap * (cols - 1)) / cols
        ch = (y + h - top_y - gap * (rows - 1)) / rows
        for idx, p in enumerate(panels):
            r_i, c_i = divmod(idx, cols)
            px0 = x + c_i * (cw + gap)
            py0 = top_y + r_i * (ch + gap)
            hl = bool(p.get("highlight"))
            card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, round(px0 * px), round(py0 * py), max(1, round(cw * px)), max(1, round(ch * py)))
            card.name = f"{prefix}panel-{idx}"
            card.fill.solid()
            card.fill.fore_color.rgb = RGBColor.from_string(tok["surface_alt"])
            card.line.color.rgb = RGBColor.from_string(tok["accent"] if hl else tok["hairline"])
            card.line.width = Pt(1.8 if hl else 0.9)
            _clear_shadow(card)
            created.append(card)
            vals = [float(v) for v in p["values"]]
            col = tok["accent"] if hl else tok["total"]
            # 左标题（56% 宽）与右终值（34% 宽，起于 62%），确保零重叠
            created.append(_add_tb(slide, px0 + 10, py0 + 8, max(20.0, cw * 0.54), 30, px, py, _clean_text(p.get("title") or f"组{idx+1}"), size_pt=14.0, color_hex=tok["ink"], bold=True, font_name=font_name, name=f"{prefix}ptitle-{idx}"))
            created.append(_add_tb(slide, px0 + cw * 0.64, py0 + 8, max(20.0, cw * 0.32), 30, px, py, _fmt_num(vals[-1], unit), size_pt=14.0, color_hex=col, bold=True, align="right", font_name=font_name, name=f"{prefix}pval-{idx}"))
            ix0, ix1 = px0 + 16.0, px0 + cw - 16.0
            iy0, iy1 = py0 + 46.0, py0 + ch - 18.0
            coords = [
                (ix0 + (j / max(1, len(vals) - 1)) * (ix1 - ix0), iy1 - ((v - v_min) / (v_max - v_min)) * (iy1 - iy0))
                for j, v in enumerate(vals)
            ]
            for j in range(len(coords) - 1):
                created.append(_add_line(slide, coords[j][0], coords[j][1], coords[j + 1][0], coords[j + 1][1], px, py, col, 2.0, f"{prefix}p{idx}-seg-{j}"))
            # 补齐末点圆点与 SVG 同步
            lx, ly = coords[-1]
            end_dot = slide.shapes.add_shape(MSO_SHAPE.OVAL, round((lx - 5) * px), round((ly - 5) * py), max(1, round(10 * px)), max(1, round(10 * py)))
            end_dot.name = f"{prefix}p{idx}-end"
            end_dot.fill.solid()
            end_dot.fill.fore_color.rgb = RGBColor.from_string(col)
            end_dot.line.fill.background()
            _clear_shadow(end_dot)
            created.append(end_dot)

    return created
