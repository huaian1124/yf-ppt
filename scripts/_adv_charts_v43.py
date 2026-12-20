"""v4.3.0 出版级高阶原生图表扩展：项目里程碑甘特图（gantt）与转化漏斗图（funnel）。

设计约束：
1. 规格校验与 SVG 预览 100% 纯 Python 标准库（兼容 python -S）；
2. 全部文本经过 XML 1.0 非法控制字符清洗与 HTML/XML 实体转义；
3. PPTX 侧延迟导入 python-pptx，清除默认阴影、锁定 <a:ea> 中文字体、保证 >=14pt 且对比度达标。
"""
from __future__ import annotations

from html import escape
import math
import re
from typing import Any

from _adv_charts_v33 import (
    _add_textbox,
    _apply_ea_font,
    _clear_shadow,
    _esc,
    _extract_palette,
    _fmt_num,
    _hex_to_rgb,
    _is_finite_num,
    _lerp_hex,
    _norm_hex,
    _pick_readable_ink,
    _relative_luminance,
    _sanitize_xml,
    _style_run,
)

V43_ADV_CHART_KINDS: tuple[str, ...] = ("gantt", "funnel")


def validate_v43_chart_spec(spec: dict[str, Any]) -> None:
    """严格校验 gantt 与 funnel 图表规范（纯标准库）。"""
    if not isinstance(spec, dict):
        raise ValueError("图表 spec 必须是 dict。")
    cid = str(spec.get("id") or "").strip()
    if not cid:
        raise ValueError("图表 spec 缺少非空字段 'id'。")
    kind = str(spec.get("kind") or spec.get("type") or "").strip().lower()
    if kind not in V43_ADV_CHART_KINDS:
        raise ValueError(f"不支持的 v4.3 图表类型：{kind}，仅支持 {V43_ADV_CHART_KINDS}。")

    if kind == "gantt":
        tasks = spec.get("tasks")
        if not isinstance(tasks, list) or not (2 <= len(tasks) <= 10):
            raise ValueError(f"gantt 图表 {cid} 的 'tasks' 须为 2–10 项列表。")
        for idx, t in enumerate(tasks):
            if not isinstance(t, dict):
                raise ValueError(f"gantt 图表 {cid} tasks[{idx}] 必须为字典。")
            if not str(t.get("name") or "").strip():
                raise ValueError(f"gantt 图表 {cid} tasks[{idx}].name 不能为空。")
            if not _is_finite_num(t.get("start")) or not _is_finite_num(t.get("end")):
                raise ValueError(f"gantt 图表 {cid} tasks[{idx}] 的 start/end 必须为有限实数。")
            if float(t["end"]) < float(t["start"]):
                raise ValueError(f"gantt 图表 {cid} tasks[{idx}] 的 end 不能小于 start。")
            prog = t.get("progress")
            if prog is not None:
                if not _is_finite_num(prog) or not (0.0 <= float(prog) <= 1.0):
                    raise ValueError(f"gantt 图表 {cid} tasks[{idx}].progress 须在 0.0..1.0 之间。")
        today = spec.get("today")
        if today is not None and not _is_finite_num(today):
            raise ValueError(f"gantt 图表 {cid} 的 today 必须为有限实数。")

    elif kind == "funnel":
        stages = spec.get("stages")
        if not isinstance(stages, list) or not (2 <= len(stages) <= 8):
            raise ValueError(f"funnel 图表 {cid} 的 'stages' 须为 2–8 项列表。")
        for idx, st in enumerate(stages):
            if not isinstance(st, dict):
                raise ValueError(f"funnel 图表 {cid} stages[{idx}] 必须为字典。")
            if not str(st.get("name") or "").strip():
                raise ValueError(f"funnel 图表 {cid} stages[{idx}].name 不能为空。")
            val = st.get("value")
            if not _is_finite_num(val) or float(val) < 0.0:
                raise ValueError(f"funnel 图表 {cid} stages[{idx}].value 必须为非负有限实数。")
        if max(float(s["value"]) for s in stages) <= 0.0:
            raise ValueError(f"funnel 图表 {cid} 至少需有一个正数值阶段。")


def _gantt_axis_bounds(tasks: list[dict[str, Any]], today: float | None) -> tuple[float, float, list[float]]:
    starts = [float(t["start"]) for t in tasks]
    ends = [float(t["end"]) for t in tasks]
    lo = min(starts)
    hi = max(ends)
    if today is not None:
        lo = min(lo, today)
        hi = max(hi, today)
    if hi <= lo:
        hi = lo + 1.0
    # 构造等距整数刻度（如 0/2/4/6/8/10），杜绝末尾出现半距挤压
    raw_lo = 0.0 if (0.0 < lo <= 2.0 and hi >= 6.0) else math.floor(lo)
    span = hi - raw_lo
    if span >= 4.0:
        step = max(1.0, float(math.ceil(span / 5.0)))
        if step > 1.0 and step % 2 != 0 and span <= 12.0:
            step = 2.0
        axis_hi = raw_lo + math.ceil((hi - raw_lo) / step) * step
        ticks: list[float] = []
        cur = raw_lo
        while cur <= axis_hi + 1e-6 and len(ticks) < 8:
            ticks.append(round(cur, 2))
            cur += step
        return ticks[0], ticks[-1], ticks
    step = span / 4.0
    ticks = [round(raw_lo + i * step, 2) for i in range(5)]
    return ticks[0], ticks[-1], ticks


def _fmt_comma_num(v: float) -> str:
    """千分位格式化（整数无小数点，小数保留最多 2 位）。"""
    if abs(v - round(v)) < 1e-6:
        return f"{int(round(v)):,}"
    return f"{v:,.2f}".rstrip("0").rstrip(".")


def _gantt_group_colors(tasks: list[dict[str, Any]], pal: dict[str, str]) -> dict[str, str]:
    groups: list[str] = []
    for t in tasks:
        g = str(t.get("group") or "默认").strip()
        if g not in groups:
            groups.append(g)
    candidates = [
        pal["accent"],
        pal["bar_color"],
        pal["line_color"],
        _lerp_hex(pal["accent"], pal["ink"], 0.35),
        _lerp_hex(pal["bar_color"], pal["ink"], 0.35),
    ]
    return {g: candidates[i % len(candidates)] for i, g in enumerate(groups)}


def _render_gantt_svg(spec: dict[str, Any], pal: dict[str, str], width: float, height: float) -> str:
    tasks: list[dict[str, Any]] = spec["tasks"]
    title = _sanitize_xml(spec.get("title") or "").strip()
    unit = _sanitize_xml(spec.get("unit") or "").strip()
    today = float(spec["today"]) if spec.get("today") is not None else None
    t_min, t_max, ticks = _gantt_axis_bounds(tasks, today)
    span = max(1e-6, t_max - t_min)
    group_colors = _gantt_group_colors(tasks, pal)

    pad_l = max(236.0, width * 0.27)
    pad_r = 108.0
    pad_t = 82.0 if title else 52.0
    pad_b = 50.0
    plot_w = max(160.0, width - pad_l - pad_r)
    plot_h = max(120.0, height - pad_t - pad_b)
    n = len(tasks)
    row_h = plot_h / n
    bar_h = min(32.0, max(18.0, row_h * 0.52))
    is_dark = _relative_luminance(pal["surface"]) < 0.25
    zebra = _lerp_hex(pal["surface"], pal["ink"], 0.04 if not is_dark else 0.06)

    def _sx(val: float) -> float:
        return pad_l + ((val - t_min) / span) * plot_w

    parts: list[str] = [
        f'<rect x="0" y="0" width="{width:.1f}" height="{height:.1f}" rx="6" fill="#{pal["surface"]}" stroke="#{pal["hairline"]}" stroke-width="1"/>'
    ]
    if title:
        parts.append(
            f'<text x="24" y="38" fill="#{pal["ink"]}" font-size="22" font-weight="700">{_esc(title)}</text>'
        )

    # 顶部分度标尺与垂直虚线网格
    for tk in ticks:
        tx = _sx(tk)
        lbl = f"{_fmt_num(tk)}{unit}"
        parts.append(
            f'<line x1="{tx:.1f}" y1="{pad_t - 6:.1f}" x2="{tx:.1f}" y2="{pad_t + plot_h:.1f}" '
            f'stroke="#{pal["hairline"]}" stroke-width="1" stroke-dasharray="3,4"/>'
        )
        parts.append(
            f'<text x="{tx:.1f}" y="{pad_t - 14:.1f}" fill="#{pal["muted"]}" font-size="16" '
            f'text-anchor="middle" font-weight="600">{_esc(lbl)}</text>'
        )

    for idx, t in enumerate(tasks):
        ry = pad_t + idx * row_h
        cy = ry + row_h / 2.0
        if idx % 2 == 1:
            parts.append(
                f'<rect x="12" y="{ry:.1f}" width="{width - 24:.1f}" height="{row_h:.1f}" fill="#{zebra}"/>'
            )
        parts.append(
            f'<line x1="12" y1="{ry + row_h:.1f}" x2="{width - 12:.1f}" y2="{ry + row_h:.1f}" '
            f'stroke="#{pal["hairline"]}" stroke-width="0.8"/>'
        )
        name = _sanitize_xml(t["name"])
        parts.append(
            f'<text x="{pad_l - 16:.1f}" y="{cy + 6:.1f}" fill="#{pal["ink"]}" font-size="18" '
            f'font-weight="600" text-anchor="end">{_esc(name)}</text>'
        )

        st = float(t["start"])
        ed = float(t["end"])
        g_name = str(t.get("group") or "默认").strip()
        base_col = _norm_hex(t.get("color"), "") or group_colors[g_name]
        is_mile = bool(t.get("milestone")) or abs(ed - st) < 1e-6

        if is_mile:
            mx = _sx(st)
            r = min(13.0, bar_h * 0.45)
            pts = f"{mx:.1f},{cy - r:.1f} {mx + r:.1f},{cy:.1f} {mx:.1f},{cy + r:.1f} {mx - r:.1f},{cy:.1f}"
            parts.append(f'<polygon points="{pts}" fill="#{base_col}" stroke="#{pal["surface"]}" stroke-width="1.5"/>')
            tag_x = mx + r + 10.0
            dur_lbl = f"◆ {_fmt_num(st)}{unit}"
        else:
            x1 = _sx(st)
            x2 = max(x1 + 12.0, _sx(ed))
            bw = x2 - x1
            track_col = _lerp_hex(base_col, pal["surface"], 0.62)
            parts.append(
                f'<rect x="{x1:.1f}" y="{cy - bar_h / 2.0:.1f}" width="{bw:.1f}" height="{bar_h:.1f}" '
                f'rx="4" fill="#{track_col}" stroke="#{base_col}" stroke-width="1.2"/>'
            )
            prog = t.get("progress")
            prog_ratio = 1.0 if prog is None else max(0.0, min(1.0, float(prog)))
            if prog_ratio > 0.0:
                pw = max(4.0, bw * prog_ratio)
                parts.append(
                    f'<rect x="{x1:.1f}" y="{cy - bar_h / 2.0:.1f}" width="{pw:.1f}" height="{bar_h:.1f}" '
                    f'rx="4" fill="#{base_col}"/>'
                )
            tag_x = x2 + 10.0
            dur_lbl = f"{_fmt_num(st)}–{_fmt_num(ed)}{unit}"
            if prog is not None:
                dur_lbl += f" ({int(round(prog_ratio * 100))}%)"

        parts.append(
            f'<text x="{min(width - 14.0, tag_x):.1f}" y="{cy + 5:.1f}" fill="#{pal["muted"]}" '
            f'font-size="15" font-weight="600">{_esc(dur_lbl)}</text>'
        )

    if today is not None:
        tx = _sx(today)
        today_col = pal["line_label_color"]
        parts.append(
            f'<line x1="{tx:.1f}" y1="{pad_t - 6:.1f}" x2="{tx:.1f}" y2="{pad_t + plot_h + 4:.1f}" '
            f'stroke="#{today_col}" stroke-width="2" stroke-dasharray="5,4"/>'
        )
        parts.append(
            f'<text x="{tx:.1f}" y="{pad_t + plot_h + 24:.1f}" fill="#{today_col}" font-size="15" '
            f'font-weight="700" text-anchor="middle">当前节点 {_esc(_fmt_num(today))}{_esc(unit)}</text>'
        )

    return (
        f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {width:.1f} {height:.1f}" '
        f'width="100%" height="100%" preserveAspectRatio="xMidYMid meet" '
        f'style="display:block;font-family:\'Noto Sans SC\',\'Microsoft YaHei\',sans-serif;">'
        + "".join(parts)
        + "</svg>"
    )


def _render_funnel_svg(spec: dict[str, Any], pal: dict[str, str], width: float, height: float) -> str:
    stages: list[dict[str, Any]] = spec["stages"]
    title = _sanitize_xml(spec.get("title") or "").strip()
    unit = _sanitize_xml(spec.get("unit") or "").strip()
    n = len(stages)
    vals = [float(s["value"]) for s in stages]
    vmax = max(vals)

    pad_l = max(152.0, width * 0.18)
    pad_r = max(172.0, width * 0.20)
    pad_t = 68.0 if title else 28.0
    pad_b = 28.0
    funnel_w = max(240.0, width - pad_l - pad_r)
    funnel_cx = pad_l + funnel_w / 2.0
    plot_h = max(140.0, height - pad_t - pad_b)
    gap = 10.0
    band_h = (plot_h - gap * (n - 1)) / n

    parts: list[str] = [
        f'<rect x="0" y="0" width="{width:.1f}" height="{height:.1f}" rx="6" fill="#{pal["surface"]}" stroke="#{pal["hairline"]}" stroke-width="1"/>'
    ]
    if title:
        parts.append(
            f'<text x="24" y="38" fill="#{pal["ink"]}" font-size="22" font-weight="700">{_esc(title)}</text>'
        )

    # 幂律连续收敛梯形映射：确保每一级严格单调收窄、零平底矩形断层
    base_col = pal["accent"]
    end_col = pal["bar_color"]
    min_top_ratio = 0.30
    top_widths = [(min_top_ratio + (1.0 - min_top_ratio) * ((max(0.0, v) / vmax) ** 0.58)) * funnel_w for v in vals]
    for i in range(1, n):
        if top_widths[i] >= top_widths[i - 1] - 16.0:
            top_widths[i] = max(min_top_ratio * funnel_w * 0.72, top_widths[i - 1] - 26.0)

    for i, st in enumerate(stages):
        y1 = pad_t + i * (band_h + gap)
        y2 = y1 + band_h
        cy = (y1 + y2) / 2.0
        w_top = top_widths[i]
        w_bot = top_widths[i + 1] if i + 1 < n else max(min_top_ratio * funnel_w * 0.62, w_top * 0.78)
        t_mix = i / max(1, n - 1)
        fill_hex = _norm_hex(st.get("color"), "") or _lerp_hex(base_col, end_col, t_mix * 0.78)
        ink_on_fill = _pick_readable_ink(fill_hex, "161412", "FFFFFF")

        x_tl = funnel_cx - w_top / 2.0
        x_tr = funnel_cx + w_top / 2.0
        x_br = funnel_cx + w_bot / 2.0
        x_bl = funnel_cx - w_bot / 2.0
        pts = f"{x_tl:.1f},{y1:.1f} {x_tr:.1f},{y1:.1f} {x_br:.1f},{y2:.1f} {x_bl:.1f},{y2:.1f}"
        parts.append(f'<polygon points="{pts}" fill="#{fill_hex}"/>')

        # 左侧阶段名
        parts.append(
            f'<text x="{pad_l - 16:.1f}" y="{cy + 6:.1f}" fill="#{pal["ink"]}" font-size="18" '
            f'font-weight="600" text-anchor="end">{_esc(st["name"])}</text>'
        )
        # 梯形内部核心数值（统一千分位）
        val_lbl = f"{_fmt_comma_num(vals[i])}{unit}"
        parts.append(
            f'<text x="{funnel_cx:.1f}" y="{cy + 7:.1f}" fill="#{ink_on_fill}" font-size="20" '
            f'font-weight="700" text-anchor="middle">{_esc(val_lbl)}</text>'
        )
        # 右侧环比转化率 / 累计转化率
        rx_start = max(x_tr, x_br) + 12.0
        rx_text = width - pad_r + 20.0
        if i == 0:
            rate_lbl = "基准 100%"
        else:
            prev_v = vals[i - 1]
            step_pct = (vals[i] / prev_v * 100.0) if prev_v > 0 else 0.0
            tot_pct = (vals[i] / vals[0] * 100.0) if vals[0] > 0 else 0.0
            rate_lbl = f"环节 {step_pct:.1f}% · 总 {tot_pct:.1f}%"
        parts.append(
            f'<line x1="{rx_start:.1f}" y1="{cy:.1f}" x2="{rx_text - 8:.1f}" y2="{cy:.1f}" '
            f'stroke="#{pal["hairline"]}" stroke-width="1"/>'
        )
        parts.append(
            f'<text x="{rx_text:.1f}" y="{cy + 5:.1f}" fill="#{pal["muted"]}" font-size="15" '
            f'font-weight="600">{_esc(rate_lbl)}</text>'
        )

    return (
        f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {width:.1f} {height:.1f}" '
        f'width="100%" height="100%" preserveAspectRatio="xMidYMid meet" '
        f'style="display:block;font-family:\'Noto Sans SC\',\'Microsoft YaHei\',sans-serif;">'
        + "".join(parts)
        + "</svg>"
    )


def render_v43_chart_svg(
    spec: dict[str, Any],
    tok: dict[str, Any],
    *,
    width: float = 920.0,
    height: float = 520.0,
) -> str:
    """渲染 v4.3 新增高阶图表（gantt / funnel）矢量 SVG（100% 纯标准库）。"""
    validate_v43_chart_spec(spec)
    pal = _extract_palette(tok, spec)
    kind = str(spec.get("kind") or spec.get("type") or "").strip().lower()
    if kind == "gantt":
        return _render_gantt_svg(spec, pal, width, height)
    return _render_funnel_svg(spec, pal, width, height)


def _add_trapezoid_polygon(
    slide: Any,
    x_tl: float,
    x_tr: float,
    x_br: float,
    x_bl: float,
    y1: float,
    y2: float,
    fill_hex: str,
    name: str,
    helpers: dict[str, Any],
) -> Any:
    """用 python-pptx FreeformBuilder 绘制精确居中梯形原生矢量形状。"""
    from pptx.dml.color import RGBColor
    from pptx.util import Inches

    left_x = min(x_tl, x_bl)
    builder = slide.shapes.build_freeform(Inches(x_tl - left_x), Inches(0.0))
    builder.add_line_segments(
        [
            (Inches(x_tr - left_x), Inches(0.0)),
            (Inches(x_br - left_x), Inches(y2 - y1)),
            (Inches(x_bl - left_x), Inches(y2 - y1)),
        ],
        close=True,
    )
    sh = builder.convert_to_shape(origin_x=Inches(left_x), origin_y=Inches(y1))
    sh.name = name
    r, g, b = _hex_to_rgb(fill_hex)
    sh.fill.solid()
    sh.fill.fore_color.rgb = RGBColor(r, g, b)
    sh.line.fill.background()
    _clear_shadow(helpers, sh)
    return sh


def add_v43_native_chart(
    kind: str,
    slide: Any,
    spec: dict[str, Any],
    tok: dict[str, Any],
    x_in: float,
    y_in: float,
    w_in: float,
    h_in: float,
    px: float,
    py: float,
    font_name: str,
    helpers: dict[str, Any] | None = None,
) -> list[Any]:
    """写入 100% 原生可编辑 PPTX 的 gantt 或 funnel 高阶图表（清阴影 + <a:ea> + >=14pt）。"""
    from pptx.dml.color import RGBColor
    from pptx.enum.dml import MSO_LINE_DASH_STYLE
    from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
    from pptx.enum.text import PP_ALIGN
    from pptx.util import Inches, Pt

    validate_v43_chart_spec(spec)
    hlp = helpers if isinstance(helpers, dict) else {}
    pal = _extract_palette(tok, spec)
    cid = _sanitize_xml(spec["id"])
    prefix = f"advchart-{cid}-"
    created: list[Any] = []

    def _rgb(hx: str) -> RGBColor:
        r, g, b = _hex_to_rgb(hx)
        return RGBColor(r, g, b)

    # 底板边框（无阴影）
    bg = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x_in), Inches(y_in), Inches(w_in), Inches(h_in))
    bg.name = f"{prefix}bg"
    bg.adjustments[0] = 0.02
    bg.fill.solid()
    bg.fill.fore_color.rgb = _rgb(pal["surface"])
    bg.line.color.rgb = _rgb(pal["hairline"])
    bg.line.width = Pt(0.75)
    _clear_shadow(hlp, bg)
    created.append(bg)

    title = _sanitize_xml(spec.get("title") or "").strip()
    unit = _sanitize_xml(spec.get("unit") or "").strip()
    top_pad = 0.56 if title else 0.28
    if title:
        tb = _add_textbox(
            slide, x_in + 0.18, y_in + 0.12, w_in - 0.36, 0.36,
            title, 16.0, pal["ink"], True, font_name, PP_ALIGN.LEFT, hlp,
        )
        tb.name = f"{prefix}title"
        created.append(tb)

    if kind == "gantt":
        tasks: list[dict[str, Any]] = spec["tasks"]
        today = float(spec["today"]) if spec.get("today") is not None else None
        t_min, t_max, ticks = _gantt_axis_bounds(tasks, today)
        span = max(1e-6, t_max - t_min)
        group_colors = _gantt_group_colors(tasks, pal)

        pad_l = max(2.20, w_in * 0.30)
        pad_r = 0.96
        pad_t = top_pad + 0.34
        pad_b = 0.48
        plot_w = max(1.6, w_in - pad_l - pad_r)
        plot_h = max(1.0, h_in - pad_t - pad_b)
        n = len(tasks)
        row_h = plot_h / n
        bar_h = min(0.28, max(0.16, row_h * 0.50))

        def _sx(v: float) -> float:
            return x_in + pad_l + ((v - t_min) / span) * plot_w

        for ti, tk in enumerate(ticks):
            tx = _sx(tk)
            ln = slide.shapes.add_connector(
                MSO_CONNECTOR.STRAIGHT, Inches(tx), Inches(y_in + pad_t - 0.04),
                Inches(tx), Inches(y_in + pad_t + plot_h),
            )
            ln.name = f"{prefix}grid-{ti}"
            ln.line.color.rgb = _rgb(pal["hairline"])
            ln.line.width = Pt(0.75)
            ln.line.dash_style = MSO_LINE_DASH_STYLE.DASH
            _clear_shadow(hlp, ln)
            created.append(ln)
            tl = _add_textbox(
                slide, tx - 0.38, y_in + pad_t - 0.30, 0.76, 0.24,
                f"{_fmt_num(tk)}{unit}", 14.0, pal["muted"], True, font_name, PP_ALIGN.CENTER, hlp,
            )
            tl.name = f"{prefix}tick-{ti}"
            created.append(tl)

        for idx, t in enumerate(tasks):
            ry = y_in + pad_t + idx * row_h
            cy = ry + row_h / 2.0
            ntb = _add_textbox(
                slide, x_in + 0.10, cy - 0.16, pad_l - 0.20, 0.32,
                _sanitize_xml(t["name"]), 14.0, pal["ink"], True, font_name, PP_ALIGN.RIGHT, hlp,
            )
            ntb.text_frame.word_wrap = False
            ntb.name = f"{prefix}task-name-{idx}"
            created.append(ntb)

            st = float(t["start"])
            ed = float(t["end"])
            g_name = str(t.get("group") or "默认").strip()
            base_col = _norm_hex(t.get("color"), "") or group_colors[g_name]
            is_mile = bool(t.get("milestone")) or abs(ed - st) < 1e-6

            if is_mile:
                mx = _sx(st)
                d = min(0.22, bar_h)
                dm = slide.shapes.add_shape(MSO_SHAPE.DIAMOND, Inches(mx - d / 2.0), Inches(cy - d / 2.0), Inches(d), Inches(d))
                dm.name = f"{prefix}milestone-{idx}"
                dm.fill.solid()
                dm.fill.fore_color.rgb = _rgb(base_col)
                dm.line.fill.background()
                _clear_shadow(hlp, dm)
                created.append(dm)
                lbl_x = mx + d / 2.0 + 0.08
                dur_txt = f"{_fmt_num(st)}{unit}"
            else:
                x1 = _sx(st)
                x2 = max(x1 + 0.14, _sx(ed))
                bw = x2 - x1
                track_col = _lerp_hex(base_col, pal["surface"], 0.62)
                tr = slide.shapes.add_shape(
                    MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x1), Inches(cy - bar_h / 2.0), Inches(bw), Inches(bar_h),
                )
                tr.name = f"{prefix}track-{idx}"
                tr.adjustments[0] = 0.2
                tr.fill.solid()
                tr.fill.fore_color.rgb = _rgb(track_col)
                tr.line.color.rgb = _rgb(base_col)
                tr.line.width = Pt(0.75)
                _clear_shadow(hlp, tr)
                created.append(tr)

                prog = t.get("progress")
                prog_ratio = 1.0 if prog is None else max(0.0, min(1.0, float(prog)))
                if prog_ratio > 0.0:
                    pw = max(0.08, bw * prog_ratio)
                    pb = slide.shapes.add_shape(
                        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x1), Inches(cy - bar_h / 2.0), Inches(pw), Inches(bar_h),
                    )
                    pb.name = f"{prefix}bar-{idx}"
                    pb.adjustments[0] = 0.2
                    pb.fill.solid()
                    pb.fill.fore_color.rgb = _rgb(base_col)
                    pb.line.fill.background()
                    _clear_shadow(hlp, pb)
                    created.append(pb)
                lbl_x = x2 + 0.08
                dur_txt = f"{_fmt_num(st)}–{_fmt_num(ed)}{unit}"

            vtb = _add_textbox(
                slide, min(x_in + w_in - 0.92, lbl_x), cy - 0.14, 0.90, 0.28,
                dur_txt, 14.0, pal["muted"], False, font_name, PP_ALIGN.LEFT, hlp,
            )
            vtb.name = f"{prefix}dur-{idx}"
            created.append(vtb)

        if today is not None:
            tx = _sx(today)
            tln = slide.shapes.add_connector(
                MSO_CONNECTOR.STRAIGHT, Inches(tx), Inches(y_in + pad_t - 0.06),
                Inches(tx), Inches(y_in + pad_t + plot_h + 0.06),
            )
            tln.name = f"{prefix}today-line"
            tln.line.color.rgb = _rgb(pal["line_label_color"])
            tln.line.width = Pt(1.5)
            tln.line.dash_style = MSO_LINE_DASH_STYLE.DASH
            _clear_shadow(hlp, tln)
            created.append(tln)
            today_tb = _add_textbox(
                slide, max(x_in + pad_l, min(x_in + w_in - 1.50, tx - 0.72)), y_in + pad_t + plot_h + 0.08,
                1.44, 0.28, f"当前 {_fmt_num(today)}{unit}", 14.0, pal["line_label_color"], True, font_name, PP_ALIGN.CENTER, hlp,
            )
            today_tb.name = f"{prefix}today-label"
            created.append(today_tb)

    else:
        # funnel 原生梯形漏斗图（幂律连续收敛梯形，零矩形平台期，千分位直标）
        stages: list[dict[str, Any]] = spec["stages"]
        n = len(stages)
        vals = [float(s["value"]) for s in stages]
        vmax = max(vals)
        pad_l = max(1.38, w_in * 0.20)
        pad_r = max(1.42, w_in * 0.20)
        pad_t = top_pad + 0.08
        pad_b = 0.20
        funnel_w = max(2.2, w_in - pad_l - pad_r)
        funnel_cx = x_in + pad_l + funnel_w / 2.0
        plot_h = max(1.2, h_in - pad_t - pad_b)
        gap = 0.08
        band_h = (plot_h - gap * (n - 1)) / n

        base_col = pal["accent"]
        end_col = pal["bar_color"]
        min_top_ratio = 0.32
        top_widths = [(min_top_ratio + (1.0 - min_top_ratio) * ((max(0.0, v) / vmax) ** 0.58)) * funnel_w for v in vals]
        for i in range(1, n):
            if top_widths[i] >= top_widths[i - 1] - 0.18:
                top_widths[i] = max(min_top_ratio * funnel_w * 0.72, top_widths[i - 1] - 0.28)

        for i, st in enumerate(stages):
            y1 = y_in + pad_t + i * (band_h + gap)
            y2 = y1 + band_h
            cy = (y1 + y2) / 2.0
            w_top = top_widths[i]
            w_bot = top_widths[i + 1] if i + 1 < n else max(min_top_ratio * funnel_w * 0.62, w_top * 0.78)
            t_mix = i / max(1, n - 1)
            fill_hex = _norm_hex(st.get("color"), "") or _lerp_hex(base_col, end_col, t_mix * 0.78)
            ink_on_fill = _pick_readable_ink(fill_hex, "161412", "FFFFFF")

            trap = _add_trapezoid_polygon(
                slide,
                funnel_cx - w_top / 2.0,
                funnel_cx + w_top / 2.0,
                funnel_cx + w_bot / 2.0,
                funnel_cx - w_bot / 2.0,
                y1,
                y2,
                fill_hex,
                f"{prefix}stage-{i}",
                hlp,
            )
            created.append(trap)

            # 细引导线连接左右标签与梯形侧缘，消除中下段视觉断层
            mid_half_w = (w_top + w_bot) / 4.0
            left_edge = funnel_cx - mid_half_w
            right_edge = funnel_cx + mid_half_w
            if left_edge - (x_in + pad_l - 0.08) > 0.14:
                lln = slide.shapes.add_connector(
                    MSO_CONNECTOR.STRAIGHT, Inches(x_in + pad_l - 0.04), Inches(cy),
                    Inches(left_edge - 0.06), Inches(cy),
                )
                lln.name = f"{prefix}lguide-{i}"
                lln.line.color.rgb = _rgb(pal["hairline"])
                lln.line.width = Pt(0.75)
                _clear_shadow(hlp, lln)
                created.append(lln)
            if (x_in + w_in - pad_r + 0.04) - right_edge > 0.14:
                rln = slide.shapes.add_connector(
                    MSO_CONNECTOR.STRAIGHT, Inches(right_edge + 0.06), Inches(cy),
                    Inches(x_in + w_in - pad_r + 0.04), Inches(cy),
                )
                rln.name = f"{prefix}rguide-{i}"
                rln.line.color.rgb = _rgb(pal["hairline"])
                rln.line.width = Pt(0.75)
                _clear_shadow(hlp, rln)
                created.append(rln)

            ntb = _add_textbox(
                slide, x_in + 0.10, cy - 0.16, pad_l - 0.18, 0.32,
                _sanitize_xml(st["name"]), 14.0, pal["ink"], True, font_name, PP_ALIGN.RIGHT, hlp,
            )
            ntb.name = f"{prefix}name-{i}"
            created.append(ntb)

            safe_val_w = max(0.84, min(w_bot, (w_top + w_bot) * 0.5) * 0.86)
            vtb = _add_textbox(
                slide, funnel_cx - safe_val_w / 2.0, cy - 0.16, safe_val_w, 0.32,
                f"{_fmt_comma_num(vals[i])}{unit}", 15.0, ink_on_fill, True, font_name, PP_ALIGN.CENTER, hlp,
            )
            vtb.name = f"{prefix}val-{i}"
            created.append(vtb)

            if i == 0:
                rate_lbl = "基准 100%"
            else:
                prev_v = vals[i - 1]
                step_pct = (vals[i] / prev_v * 100.0) if prev_v > 0 else 0.0
                rate_lbl = f"转化 {step_pct:.1f}%"
            rtb = _add_textbox(
                slide, x_in + w_in - pad_r + 0.08, cy - 0.15, pad_r - 0.16, 0.30,
                rate_lbl, 14.0, pal["muted"], False, font_name, PP_ALIGN.LEFT, hlp,
            )
            rtb.name = f"{prefix}rate-{i}"
            created.append(rtb)

    return created
