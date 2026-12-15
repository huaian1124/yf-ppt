"""v3.0.0 扩展原生可编辑结构图解布局引擎（6 类新增：architecture / funnel / cycle / tree / hub_spoke / swimlane）。

网页 SVG 路径 100% 纯 Python 标准库（兼容 python -S），PPTX 路径延迟导入 python-pptx 并复用
native_diagrams.py 原语，保障 >=14pt 正文、<a:ea> 中文字体锁、XML 清洗与边界防重叠。
"""
from __future__ import annotations

from html import escape
import math
import re
from typing import Any

EXTRA_DIAGRAM_KINDS: tuple[str, ...] = (
    "architecture",
    "funnel",
    "cycle",
    "tree",
    "hub_spoke",
    "swimlane",
)
_XML_CTRL_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")


def _clean(raw: Any) -> str:
    return _XML_CTRL_RE.sub("", str(raw if raw is not None else ""))


def _as_str_list(raw: Any) -> list[str]:
    """安全转为字符串列表：防止把单个字符串 'Auth' 拆成 ['A','u','t','h']。"""
    if raw is None:
        return []
    if isinstance(raw, str):
        s = _clean(raw).strip()
        return [s] if s else []
    if isinstance(raw, (list, tuple)):
        out: list[str] = []
        for item in raw:
            val = _clean(item.get("title") if isinstance(item, dict) else item).strip()
            if val:
                out.append(val)
        return out
    return []


def _wrap_text(text: str, max_chars: int) -> list[str]:
    clean = _clean(text).strip()
    if not clean:
        return []
    limit = max(4, int(max_chars))
    out: list[str] = []
    for para in clean.splitlines():
        p = para.strip()
        while len(p) > limit:
            out.append(p[:limit])
            p = p[limit:]
        if p:
            out.append(p)
    return out


def _svg_text(
    x: float, y: float, text: str, *, size: float, fill: str, weight: int = 500, anchor: str = "start",
) -> str:
    return (
        f'<text x="{x:.1f}" y="{y:.1f}" fill="#{fill}" font-size="{size:.1f}" '
        f'font-weight="{weight}" text-anchor="{anchor}" '
        f'font-family="Noto Sans SC, PingFang SC, Microsoft YaHei, sans-serif">{escape(_clean(text))}</text>'
    )


def _svg_multiline(
    x: float, y: float, text: str, *, max_chars: int, size: float, fill: str,
    weight: int = 500, anchor: str = "start", max_lines: int = 3, line_gap: float = 1.32,
) -> list[str]:
    lines = _wrap_text(text, max_chars)[:max_lines]
    return [
        _svg_text(x, y + i * size * line_gap, ln, size=size, fill=fill, weight=weight, anchor=anchor)
        for i, ln in enumerate(lines)
    ]


def _trim_segment_to_rect(cx1: float, cy1: float, cx2: float, cy2: float, rw: float, rh: float, pad: float = 4.0) -> tuple[float, float, float, float]:
    """将连接两矩形中心的线段收束至两矩形外边界，避免箭头头部被卡片遮挡。"""
    dx, dy = cx2 - cx1, cy2 - cy1
    dist = math.hypot(dx, dy)
    if dist < 1e-3:
        return cx1, cy1, cx2, cy2
    ux, uy = dx / dist, dy / dist
    hx, hy = rw / 2.0 + pad, rh / 2.0 + pad
    tx = (hx / abs(ux)) if abs(ux) > 1e-6 else 1e9
    ty = (hy / abs(uy)) if abs(uy) > 1e-6 else 1e9
    step = min(tx, ty, dist * 0.42)
    return cx1 + ux * step, cy1 + uy * step, cx2 - ux * step, cy2 - uy * step


def check_diagram_overflow(spec: dict[str, Any]) -> list[dict[str, Any]]:
    """非阻断弹性密度与防溢出检查：覆盖 items、pillars、root/center 及 swimlane 多步小格。"""
    alerts: list[dict[str, Any]] = []
    if not isinstance(spec, dict):
        return alerts
    items = spec.get("items") or []
    box = spec.get("box")
    w, h = 1100.0, 560.0
    if isinstance(box, (list, tuple)) and len(box) == 4:
        b2, b3 = box[2], box[3]
        if not isinstance(b2, bool) and isinstance(b2, (int, float)) and math.isfinite(float(b2)) and float(b2) > 0:
            w = float(b2)
        if not isinstance(b3, bool) and isinstance(b3, (int, float)) and math.isfinite(float(b3)) and float(b3) > 0:
            h = float(b3)

    n = max(1, len(items))
    per_area = (w * h) / n
    char_budget = max(24, int(per_area / 1400.0))

    for idx, it in enumerate(items):
        if not isinstance(it, dict):
            continue
        chunks = [
            _clean(it.get("title") or it.get("label") or it.get("stage") or it.get("lane") or it.get("role") or ""),
            _clean(it.get("body") or ""),
        ]
        for sub_key in ("modules", "steps", "children"):
            chunks.extend(_as_str_list(it.get(sub_key)))
        total_chars = sum(len(c.strip()) for c in chunks)
        if total_chars > char_budget:
            alerts.append({
                "index": idx,
                "code": "diagram-dense-node",
                "chars": total_chars,
                "budget": char_budget,
                "message": f"图解 {spec.get('id', '')} 第 {idx + 1} 项文本共 {total_chars} 字（建议 ≤{char_budget} 字）以确保 ≥14pt 不拥挤。",
            })
        # swimlane/architecture 子格单独校验
        for sub_key in ("steps", "modules"):
            sub_list = _as_str_list(it.get(sub_key))
            if len(sub_list) >= 4:
                cell_w = max(40.0, (w * 0.78) / len(sub_list))
                cell_budget = max(10, int(cell_w / 14.0) * 2)
                for s_txt in sub_list:
                    if len(s_txt) > cell_budget:
                        alerts.append({
                            "index": idx,
                            "code": "diagram-dense-node",
                            "chars": len(s_txt),
                            "budget": cell_budget,
                            "message": f"图解 {spec.get('id', '')} 第 {idx + 1} 项子格「{s_txt[:10]}…」偏长，建议精炼。",
                        })
                        break

    for key in ("root", "center"):
        node = spec.get(key)
        if isinstance(node, dict):
            tot = len(_clean(node.get("title") or "").strip()) + len(_clean(node.get("body") or "").strip())
            if tot > 42:
                alerts.append({
                    "index": -1,
                    "code": "diagram-dense-node",
                    "chars": tot,
                    "budget": 42,
                    "message": f"图解 {spec.get('id', '')} {key} 节点共 {tot} 字，建议精简至 ≤42 字。",
                })
    for p_idx, pil in enumerate(spec.get("pillars") or ()):
        if isinstance(pil, dict):
            tot = len(_clean(pil.get("label") or pil.get("title") or "").strip()) + len(_clean(pil.get("body") or "").strip())
            if tot > 48:
                alerts.append({
                    "index": p_idx,
                    "code": "diagram-dense-node",
                    "chars": tot,
                    "budget": 48,
                    "message": f"图解 {spec.get('id', '')} 纵贯总线 {p_idx + 1} 共 {tot} 字，建议精简。",
                })
    return alerts


def render_extra_diagram_svg(
    kind: str,
    spec: dict[str, Any],
    tok: dict[str, str],
    x: float,
    top_y: float,
    w: float,
    area_h: float,
    hl: int | None,
) -> list[str]:
    """为 6 类新增结构图解生成纯标准库 SVG 元素列表（含箭头、防越界与精确 highlight 索引）。"""
    parts: list[str] = []
    items = spec.get("items") or []

    if kind == "architecture":
        pillars = [p for p in (spec.get("pillars") or ()) if isinstance(p, dict)][:2]
        pillar_w = min(150.0, w * 0.16) if pillars else 0.0
        gap_p = 14.0 if pillars else 0.0
        stack_w = max(180.0, w - len(pillars) * (pillar_w + gap_p))
        n = len(items)
        gap_y = 14.0
        row_h = max(44.0, (area_h - gap_y * (n - 1)) / max(1, n))
        for i, it in enumerate(items):
            ry = top_y + i * (row_h + gap_y)
            active = i == hl
            fill = tok["accent_tint"] if active else tok["surface"]
            stroke = tok["accent"] if active else tok["hairline"]
            parts.append(f'<rect x="{x:.1f}" y="{ry:.1f}" width="{stack_w:.1f}" height="{row_h:.1f}" rx="8" fill="#{fill}" stroke="#{stroke}" stroke-width="{"2.2" if active else "1.2"}"/>')
            lbl = _clean(it.get("label") or it.get("title") or f"L{i+1}")
            lbl_w = min(180.0, stack_w * 0.25)
            parts.append(f'<rect x="{x:.1f}" y="{ry:.1f}" width="{lbl_w:.1f}" height="{row_h:.1f}" rx="8" fill="#{tok["accent"] if active else tok["surface_alt"]}"/>')
            parts.append(_svg_text(x + lbl_w / 2, ry + row_h / 2 + 6, lbl, size=16, fill=tok["on_accent"] if active else tok["ink"], weight=700, anchor="middle"))
            mods = _as_str_list(it.get("modules"))
            if mods:
                mx0 = x + lbl_w + 12.0
                avail_w = max(40.0, stack_w - lbl_w - 24.0)
                mgap = min(10.0, avail_w * 0.04) if len(mods) > 1 else 0.0
                mw = max(18.0, (avail_w - mgap * (len(mods) - 1)) / len(mods))
                mh = max(26.0, row_h - 18.0)
                for j, m in enumerate(mods):
                    mx = mx0 + j * (mw + mgap)
                    parts.append(f'<rect x="{mx:.1f}" y="{ry + 9:.1f}" width="{mw:.1f}" height="{mh:.1f}" rx="6" fill="#{tok["surface"]}" stroke="#{tok["hairline"]}" stroke-width="1"/>')
                    parts.append(_svg_text(mx + mw / 2, ry + 9 + mh / 2 + 5, m, size=14, fill=tok["ink"], weight=600, anchor="middle"))
            elif it.get("body"):
                parts.append(_svg_text(x + lbl_w + 18.0, ry + row_h / 2 + 5, _clean(it["body"]), size=14, fill=tok["muted"]))
        for p_idx, pil in enumerate(pillars):
            px0 = x + stack_w + gap_p + p_idx * (pillar_w + gap_p)
            parts.append(f'<rect x="{px0:.1f}" y="{top_y:.1f}" width="{pillar_w:.1f}" height="{area_h:.1f}" rx="8" fill="#{tok["accent_tint"]}" stroke="#{tok["accent"]}" stroke-width="1.8"/>')
            plbl = _clean(pil.get("label") or pil.get("title") or f"总线{p_idx+1}")
            pbody = _clean(pil.get("body") or "")
            parts.extend(_svg_multiline(px0 + pillar_w / 2, top_y + 34, plbl, max_chars=8, size=16, fill=tok["accent_text"], weight=700, anchor="middle", max_lines=2))
            if pbody:
                parts.extend(_svg_multiline(px0 + pillar_w / 2, top_y + 96, pbody, max_chars=9, size=14, fill=tok["muted"], anchor="middle", max_lines=5))

    elif kind == "funnel":
        n = len(items)
        gap_y = 12.0
        row_h = max(44.0, (area_h - gap_y * (n - 1)) / max(1, n))
        for i, it in enumerate(items):
            ratio = 1.0 - (i / max(1, n - 1)) * 0.46 if n > 1 else 0.85
            bw = w * ratio
            bx = x + (w - bw) / 2.0
            by = top_y + i * (row_h + gap_y)
            active = i == hl
            fill = tok["accent"] if active else (tok["accent_tint"] if i == 0 else tok["surface"])
            stroke = tok["accent"] if (active or i == 0) else tok["hairline"]
            ink = tok["on_accent"] if active else tok["ink"]
            sub_ink = tok["on_accent"] if active else tok["muted"]
            parts.append(f'<rect x="{bx:.1f}" y="{by:.1f}" width="{bw:.1f}" height="{row_h:.1f}" rx="8" fill="#{fill}" stroke="#{stroke}" stroke-width="{"2" if active else "1.2"}"/>')
            stage = _clean(it.get("stage") or it.get("title") or f"阶段 {i+1}")
            val = _clean(it.get("value") or "")
            body = _clean(it.get("body") or "")
            label = f"{stage}  {val}".strip()
            parts.append(_svg_text(x + w / 2, by + row_h * (0.44 if body else 0.58), label, size=17, fill=ink, weight=700, anchor="middle"))
            if body:
                cap = max(8, int(bw / 16.0))
                b_txt = body[:cap] + ("…" if len(body) > cap else "")
                parts.append(_svg_text(x + w / 2, by + row_h * 0.78, b_txt, size=14, fill=sub_ink, anchor="middle"))

    elif kind == "cycle":
        n = len(items)
        cx, cy = x + w / 2.0, top_y + area_h / 2.0
        rx, ry = w * 0.35, area_h * 0.34
        nw = min(210.0, w * (0.22 if n >= 5 else 0.25))
        nh = min(96.0, area_h * (0.22 if n >= 5 else 0.26))
        pts = [(cx + rx * math.cos(-math.pi / 2.0 + 2.0 * math.pi * i / n), cy + ry * math.sin(-math.pi / 2.0 + 2.0 * math.pi * i / n)) for i in range(n)]
        # 节点外沿顺时针方向连线 + 箭头三角形（不被卡片遮盖）
        for i in range(n):
            p1, p2 = pts[i], pts[(i + 1) % n]
            sx1, sy1, sx2, sy2 = _trim_segment_to_rect(p1[0], p1[1], p2[0], p2[1], nw, nh, pad=4.0)
            parts.append(f'<line x1="{sx1:.1f}" y1="{sy1:.1f}" x2="{sx2:.1f}" y2="{sy2:.1f}" stroke="#{tok["accent"]}" stroke-width="2.2"/>')
            ang = math.atan2(sy2 - sy1, sx2 - sx1)
            ah1 = (sx2 - 10 * math.cos(ang - 0.45), sy2 - 10 * math.sin(ang - 0.45))
            ah2 = (sx2 - 10 * math.cos(ang + 0.45), sy2 - 10 * math.sin(ang + 0.45))
            parts.append(f'<polygon points="{sx2:.1f},{sy2:.1f} {ah1[0]:.1f},{ah1[1]:.1f} {ah2[0]:.1f},{ah2[1]:.1f}" fill="#{tok["accent"]}"/>')
        center_lbl = _clean(spec.get("center_label") or "").strip()
        if center_lbl:
            cr = min(46.0, ry * 0.42)
            parts.append(f'<circle cx="{cx:.1f}" cy="{cy:.1f}" r="{cr:.1f}" fill="#{tok["accent_tint"]}" stroke="#{tok["accent"]}" stroke-width="1.6"/>')
            parts.extend(_svg_multiline(cx, cy - 2, center_lbl, max_chars=7, size=15, fill=tok["accent_text"], weight=700, anchor="middle", max_lines=2))
        for i, it in enumerate(items):
            nx, ny = pts[i][0] - nw / 2.0, pts[i][1] - nh / 2.0
            active = i == hl
            parts.append(f'<rect x="{nx:.1f}" y="{ny:.1f}" width="{nw:.1f}" height="{nh:.1f}" rx="10" fill="#{tok["accent_tint"] if active else tok["surface"]}" stroke="#{tok["accent"] if active else tok["hairline"]}" stroke-width="{"2.2" if active else "1.3"}"/>')
            parts.append(_svg_text(nx + nw / 2, ny + 30, _clean(it.get("title") or f"环节 {i+1}"), size=16, fill=tok["ink"], weight=700, anchor="middle"))
            if it.get("body"):
                parts.extend(_svg_multiline(nx + nw / 2, ny + 54, _clean(it["body"]), max_chars=max(8, int(nw / 16)), size=14, fill=tok["muted"], anchor="middle", max_lines=2))

    elif kind == "tree":
        explicit_root = isinstance(spec.get("root"), dict)
        root_item = spec["root"] if explicit_root else items[0]
        branches = items if explicit_root else items[1:]
        idx_offset = 0 if explicit_root else 1
        root_active = (not explicit_root and hl == 0)
        rw, rh = min(320.0, w * 0.42), 82.0
        rx0 = x + (w - rw) / 2.0
        ry0 = top_y + 8.0
        parts.append(f'<rect x="{rx0:.1f}" y="{ry0:.1f}" width="{rw:.1f}" height="{rh:.1f}" rx="10" fill="#{tok["accent"]}" stroke="#{tok["ink"] if root_active else tok["accent"]}" stroke-width="{"2.5" if root_active else "1"}"/>')
        parts.append(_svg_text(rx0 + rw / 2, ry0 + 36, _clean(root_item.get("title") or "核心主题"), size=18, fill=tok["on_accent"], weight=700, anchor="middle"))
        if root_item.get("body"):
            rb = _clean(root_item["body"])
            parts.append(_svg_text(rx0 + rw / 2, ry0 + 62, rb[:24] + ("…" if len(rb) > 24 else ""), size=14, fill=tok["on_accent"], anchor="middle"))
        m = max(1, len(branches))
        gap_x = 18.0
        bw = (w - gap_x * (m - 1)) / m
        by0 = ry0 + rh + 66.0
        bh = max(110.0, area_h - (by0 - top_y) - 10.0)
        mid_y = ry0 + rh + 33.0
        parts.append(f'<line x1="{rx0 + rw / 2:.1f}" y1="{ry0 + rh:.1f}" x2="{rx0 + rw / 2:.1f}" y2="{mid_y:.1f}" stroke="#{tok["accent"]}" stroke-width="2"/>')
        if m > 1:
            parts.append(f'<line x1="{x + bw / 2:.1f}" y1="{mid_y:.1f}" x2="{x + w - bw / 2:.1f}" y2="{mid_y:.1f}" stroke="#{tok["accent"]}" stroke-width="2"/>')
        for i, br in enumerate(branches):
            bx = x + i * (bw + gap_x)
            bcx = bx + bw / 2.0
            active = (i + idx_offset) == hl
            parts.append(f'<line x1="{bcx:.1f}" y1="{mid_y:.1f}" x2="{bcx:.1f}" y2="{by0:.1f}" stroke="#{tok["accent"]}" stroke-width="2"/>')
            parts.append(f'<rect x="{bx:.1f}" y="{by0:.1f}" width="{bw:.1f}" height="{bh:.1f}" rx="8" fill="#{tok["accent_tint"] if active else tok["surface"]}" stroke="#{tok["accent"] if active else tok["hairline"]}" stroke-width="{"2.2" if active else "1.2"}"/>')
            parts.extend(_svg_multiline(bcx, by0 + 32, _clean(br.get("title") or f"分支 {i+1}"), max_chars=max(7, int(bw / 18)), size=16, fill=tok["ink"], weight=700, anchor="middle", max_lines=2))
            ch_list = _as_str_list(br.get("children"))
            body = " · ".join(ch_list[:4]) if ch_list else _clean(br.get("body") or "")
            if body:
                parts.extend(_svg_multiline(bcx, by0 + 78, body, max_chars=max(8, int(bw / 16)), size=14, fill=tok["muted"], anchor="middle", max_lines=3))

    elif kind == "hub_spoke":
        explicit_center = isinstance(spec.get("center"), dict)
        center = spec["center"] if explicit_center else items[0]
        spokes = items if explicit_center else items[1:]
        idx_offset = 0 if explicit_center else 1
        cx, cy = x + w / 2.0, top_y + area_h / 2.0
        cw, ch = min(210.0, w * 0.24), min(110.0, area_h * 0.26)
        sw, sh = min(210.0, w * 0.24), min(92.0, area_h * 0.22)
        rx, ry = w * 0.35, area_h * 0.34
        n = max(1, len(spokes))
        for i, sp in enumerate(spokes):
            ang = -math.pi / 2.0 + (2.0 * math.pi * i / n)
            sx, sy = cx + rx * math.cos(ang), cy + ry * math.sin(ang)
            parts.append(f'<line x1="{cx:.1f}" y1="{cy:.1f}" x2="{sx:.1f}" y2="{sy:.1f}" stroke="#{tok["accent"]}" stroke-width="2"/>')
            active = (i + idx_offset) == hl
            parts.append(f'<rect x="{sx - sw / 2:.1f}" y="{sy - sh / 2:.1f}" width="{sw:.1f}" height="{sh:.1f}" rx="8" fill="#{tok["accent_tint"] if active else tok["surface"]}" stroke="#{tok["accent"] if active else tok["hairline"]}" stroke-width="{"2.2" if active else "1.2"}"/>')
            parts.append(_svg_text(sx, sy - 6, _clean(sp.get("title") or f"节点 {i+1}"), size=15, fill=tok["ink"], weight=700, anchor="middle"))
            if sp.get("body"):
                sb = _clean(sp["body"])
                parts.append(_svg_text(sx, sy + 20, sb[:14] + ("…" if len(sb) > 14 else ""), size=14, fill=tok["muted"], anchor="middle"))
        parts.append(f'<rect x="{cx - cw / 2:.1f}" y="{cy - ch / 2:.1f}" width="{cw:.1f}" height="{ch:.1f}" rx="14" fill="#{tok["accent"]}"/>')
        parts.append(_svg_text(cx, cy - 4, _clean(center.get("title") or "核心枢纽"), size=18, fill=tok["on_accent"], weight=700, anchor="middle"))
        if center.get("body"):
            cb = _clean(center["body"])
            parts.append(_svg_text(cx, cy + 24, cb[:14] + ("…" if len(cb) > 14 else ""), size=14, fill=tok["on_accent"], anchor="middle"))

    elif kind == "swimlane":
        n = len(items)
        gap_y = 14.0
        lane_h = max(60.0, (area_h - gap_y * (n - 1)) / max(1, n))
        hdr_w = min(180.0, w * 0.20)
        for i, lane in enumerate(items):
            ly = top_y + i * (lane_h + gap_y)
            active = i == hl
            parts.append(f'<rect x="{x:.1f}" y="{ly:.1f}" width="{w:.1f}" height="{lane_h:.1f}" rx="8" fill="#{tok["surface_alt"]}" stroke="#{tok["hairline"]}" stroke-width="1"/>')
            parts.append(f'<rect x="{x:.1f}" y="{ly:.1f}" width="{hdr_w:.1f}" height="{lane_h:.1f}" rx="8" fill="#{tok["accent"] if active else tok["surface"]}" stroke="#{tok["accent"] if active else tok["hairline"]}"/>')
            role = _clean(lane.get("lane") or lane.get("role") or lane.get("title") or f"泳道 {i+1}")
            parts.append(_svg_text(x + hdr_w / 2, ly + lane_h / 2 + 6, role, size=16, fill=tok["on_accent"] if active else tok["ink"], weight=700, anchor="middle"))
            steps = _as_str_list(lane.get("steps"))
            if steps:
                sx0 = x + hdr_w + 16.0
                avail_w = max(60.0, w - hdr_w - 32.0)
                sgap = min(22.0, avail_w * 0.05) if len(steps) > 1 else 0.0
                sw = max(24.0, (avail_w - sgap * (len(steps) - 1)) / len(steps))
                sh = max(34.0, lane_h - 22.0)
                max_ch = max(4, int(sw / 15.0))
                for j, st in enumerate(steps):
                    sx = sx0 + j * (sw + sgap)
                    parts.append(f'<rect x="{sx:.1f}" y="{ly + 11:.1f}" width="{sw:.1f}" height="{sh:.1f}" rx="6" fill="#{tok["surface"]}" stroke="#{tok["accent"] if active else tok["hairline"]}" stroke-width="1.2"/>')
                    st_lbl = st[:max_ch] + ("…" if len(st) > max_ch else "")
                    parts.append(_svg_text(sx + sw / 2, ly + 11 + sh / 2 + 5, st_lbl, size=14, fill=tok["ink"], weight=600, anchor="middle"))
                    if j + 1 < len(steps):
                        ay = ly + 11 + sh / 2
                        ax1, ax2 = sx + sw + 2.0, sx + sw + sgap - 2.0
                        parts.append(f'<line x1="{ax1:.1f}" y1="{ay:.1f}" x2="{ax2:.1f}" y2="{ay:.1f}" stroke="#{tok["accent"]}" stroke-width="1.8"/>')
                        parts.append(f'<polygon points="{ax2:.1f},{ay:.1f} {ax2 - 6:.1f},{ay - 4:.1f} {ax2 - 6:.1f},{ay + 4:.1f}" fill="#{tok["accent"]}"/>')
            elif lane.get("body"):
                parts.append(_svg_text(x + hdr_w + 18.0, ly + lane_h / 2 + 5, _clean(lane["body"]), size=14, fill=tok["muted"]))

    return parts


def add_extra_native_diagram(
    kind: str,
    slide: Any,
    spec: dict[str, Any],
    tok: dict[str, str],
    x: float,
    top_y: float,
    w: float,
    area_h: float,
    px: float,
    py: float,
    hl: int | None,
    font_name: str,
    prefix: str,
    helpers: dict[str, Any],
) -> list[Any]:
    """为 6 类新增结构图解写入 100% 原生可编辑 OOXML 形状与连接线（外沿收束箭头 + 精确 highlight 索引）。"""
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_CONNECTOR
    from pptx.enum.text import PP_ALIGN
    from pptx.util import Pt

    add_card = helpers["add_card"]
    add_arrow = helpers["add_arrow"]
    write_lines = helpers["write_lines"]
    clear_shadow = helpers["clear_shadow"]
    items = spec.get("items") or []
    created: list[Any] = []

    def _plain_line(x1: float, y1: float, x2: float, y2: float, color_hex: str, name: str) -> Any:
        c = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, round(x1 * px), round(y1 * py), round(x2 * px), round(y2 * py))
        c.name = name
        c.line.color.rgb = RGBColor.from_string(color_hex)
        c.line.width = Pt(1.8)
        clear_shadow(c)
        return c

    if kind == "architecture":
        pillars = [p for p in (spec.get("pillars") or ()) if isinstance(p, dict)][:2]
        pillar_w = min(170.0, w * 0.16) if pillars else 0.0
        gap_p = 14.0 if pillars else 0.0
        stack_w = max(180.0, w - len(pillars) * (pillar_w + gap_p))
        n = len(items)
        gap_y = 16.0
        row_h = max(48.0, (area_h - gap_y * (n - 1)) / max(1, n))
        for i, it in enumerate(items):
            ry = top_y + i * (row_h + gap_y)
            active = i == hl
            created.append(add_card(slide, x, ry, stack_w, row_h, px, py, fill_hex=tok["accent_tint"] if active else tok["surface"], border_hex=tok["accent"] if active else tok["hairline"], border_pt=2.0 if active else 1.0, name=f"{prefix}row-{i}"))
            lbl_w = min(200.0, stack_w * 0.25)
            lbl_box = add_card(slide, x, ry, lbl_w, row_h, px, py, fill_hex=tok["accent"] if active else tok["surface_alt"], border_hex=tok["accent"] if active else tok["hairline"], border_pt=1.0, name=f"{prefix}lbl-{i}")
            write_lines(lbl_box, [(_clean(it.get("label") or it.get("title") or f"L{i+1}"), 15.0, tok["on_accent"] if active else tok["ink"], True)], font_name=font_name, align=PP_ALIGN.CENTER, margin_pt=6.0)
            created.append(lbl_box)
            mods = _as_str_list(it.get("modules"))
            if mods:
                mx0 = x + lbl_w + 12.0
                avail_w = max(40.0, stack_w - lbl_w - 24.0)
                mgap = min(10.0, avail_w * 0.04) if len(mods) > 1 else 0.0
                mw = max(20.0, (avail_w - mgap * (len(mods) - 1)) / len(mods))
                mh = max(30.0, row_h - 18.0)
                for j, m in enumerate(mods):
                    mx = mx0 + j * (mw + mgap)
                    mc = add_card(slide, mx, ry + 9.0, mw, mh, px, py, fill_hex=tok["surface"], border_hex=tok["hairline"], border_pt=0.9, name=f"{prefix}mod-{i}-{j}")
                    write_lines(mc, [(m, 14.0, tok["ink"], False)], font_name=font_name, align=PP_ALIGN.CENTER, margin_pt=4.0)
                    created.append(mc)
            elif it.get("body"):
                bc = add_card(slide, x + lbl_w + 12.0, ry + 9.0, max(40.0, stack_w - lbl_w - 24.0), max(30.0, row_h - 18.0), px, py, fill_hex=tok["surface"], border_hex=tok["hairline"], border_pt=0.8, name=f"{prefix}body-{i}")
                write_lines(bc, [(_clean(it["body"]), 14.0, tok["muted"], False)], font_name=font_name, margin_pt=6.0)
                created.append(bc)
        for p_idx, pil in enumerate(pillars):
            px0 = x + stack_w + gap_p + p_idx * (pillar_w + gap_p)
            pc = add_card(slide, px0, top_y, pillar_w, area_h, px, py, fill_hex=tok["accent_tint"], border_hex=tok["accent"], border_pt=1.6, name=f"{prefix}pillar-{p_idx}")
            write_lines(pc, [(_clean(pil.get("label") or pil.get("title") or f"总线{p_idx+1}"), 16.0, tok["accent_text"], True), (_clean(pil.get("body") or ""), 14.0, tok["muted"], False)], font_name=font_name, align=PP_ALIGN.CENTER, margin_pt=8.0)
            created.append(pc)

    elif kind == "funnel":
        n = len(items)
        gap_y = 14.0
        row_h = max(48.0, (area_h - gap_y * (n - 1)) / max(1, n))
        for i, it in enumerate(items):
            ratio = 1.0 - (i / max(1, n - 1)) * 0.46 if n > 1 else 0.85
            bw = w * ratio
            bx = x + (w - bw) / 2.0
            by = top_y + i * (row_h + gap_y)
            active = i == hl
            card = add_card(slide, bx, by, bw, row_h, px, py, fill_hex=tok["accent"] if active else (tok["accent_tint"] if i == 0 else tok["surface"]), border_hex=tok["accent"] if (active or i == 0) else tok["hairline"], border_pt=2.0 if active else 1.0, name=f"{prefix}stage-{i}")
            stage = _clean(it.get("stage") or it.get("title") or f"阶段 {i+1}")
            val = _clean(it.get("value") or "")
            lines = [(f"{stage}  {val}".strip(), 16.0, tok["on_accent"] if active else tok["ink"], True)]
            if it.get("body"):
                lines.append((_clean(it["body"]), 14.0, tok["on_accent"] if active else tok["muted"], False))
            write_lines(card, lines, font_name=font_name, align=PP_ALIGN.CENTER, margin_pt=6.0)
            created.append(card)

    elif kind == "cycle":
        n = len(items)
        cx, cy = x + w / 2.0, top_y + area_h / 2.0
        rx, ry = w * 0.35, area_h * 0.34
        nw = min(220.0, w * (0.22 if n >= 5 else 0.25))
        nh = min(100.0, area_h * (0.22 if n >= 5 else 0.26))
        pts = [(cx + rx * math.cos(-math.pi / 2.0 + 2.0 * math.pi * i / n), cy + ry * math.sin(-math.pi / 2.0 + 2.0 * math.pi * i / n)) for i in range(n)]
        if spec.get("center_label"):
            cw_c, ch_c = min(150.0, rx * 0.72), min(76.0, ry * 0.72)
            cc = add_card(slide, cx - cw_c / 2, cy - ch_c / 2, cw_c, ch_c, px, py, fill_hex=tok["accent_tint"], border_hex=tok["accent"], border_pt=1.5, name=f"{prefix}center")
            write_lines(cc, [(_clean(spec["center_label"]), 15.0, tok["accent_text"], True)], font_name=font_name, align=PP_ALIGN.CENTER, margin_pt=4.0)
            created.append(cc)
        for i, it in enumerate(items):
            px_c, py_c = pts[i]
            active = i == hl
            c = add_card(slide, px_c - nw / 2, py_c - nh / 2, nw, nh, px, py, fill_hex=tok["accent_tint"] if active else tok["surface"], border_hex=tok["accent"] if active else tok["hairline"], border_pt=2.0 if active else 1.2, name=f"{prefix}node-{i}")
            write_lines(c, [(_clean(it.get("title") or f"环节 {i+1}"), 15.0, tok["ink"], True), (_clean(it.get("body") or ""), 14.0, tok["muted"], False)], font_name=font_name, align=PP_ALIGN.CENTER, margin_pt=6.0)
            created.append(c)
        # 箭头收束至节点卡片外沿后绘制，确保箭头头部清晰可见不被卡片遮盖
        for i in range(n):
            p1, p2 = pts[i], pts[(i + 1) % n]
            sx1, sy1, sx2, sy2 = _trim_segment_to_rect(p1[0], p1[1], p2[0], p2[1], nw, nh, pad=4.0)
            created.append(add_arrow(slide, sx1, sy1, sx2, sy2, px, py, color_hex=tok["accent"], name=f"{prefix}arc-{i}"))

    elif kind == "tree":
        explicit_root = isinstance(spec.get("root"), dict)
        root_item = spec["root"] if explicit_root else items[0]
        branches = items if explicit_root else items[1:]
        idx_offset = 0 if explicit_root else 1
        rw, rh = min(360.0, w * 0.44), 92.0
        rx0, ry0 = x + (w - rw) / 2.0, top_y + 8.0
        rc = add_card(slide, rx0, ry0, rw, rh, px, py, fill_hex=tok["accent"], border_hex=tok["accent"], border_pt=1.0, name=f"{prefix}root")
        write_lines(rc, [(_clean(root_item.get("title") or "核心主题"), 17.0, tok["on_accent"], True), (_clean(root_item.get("body") or ""), 14.0, tok["on_accent"], False)], font_name=font_name, align=PP_ALIGN.CENTER, margin_pt=6.0)
        created.append(rc)
        m = max(1, len(branches))
        gap_x = 18.0
        bw = (w - gap_x * (m - 1)) / m
        by0 = ry0 + rh + 66.0
        bh = max(120.0, area_h - (by0 - top_y) - 8.0)
        mid_y = ry0 + rh + 33.0
        created.append(_plain_line(rx0 + rw / 2, ry0 + rh, rx0 + rw / 2, mid_y, tok["accent"], f"{prefix}trunk"))
        if m > 1:
            created.append(_plain_line(x + bw / 2, mid_y, x + w - bw / 2, mid_y, tok["accent"], f"{prefix}rail"))
        for i, br in enumerate(branches):
            bx = x + i * (bw + gap_x)
            bcx = bx + bw / 2.0
            active = (i + idx_offset) == hl
            created.append(_plain_line(bcx, mid_y, bcx, by0, tok["accent"], f"{prefix}stem-{i}"))
            bc = add_card(slide, bx, by0, bw, bh, px, py, fill_hex=tok["accent_tint"] if active else tok["surface"], border_hex=tok["accent"] if active else tok["hairline"], border_pt=2.0 if active else 1.2, name=f"{prefix}branch-{i}")
            ch_list = _as_str_list(br.get("children"))
            body = " · ".join(ch_list[:4]) if ch_list else _clean(br.get("body") or "")
            write_lines(bc, [(_clean(br.get("title") or f"分支 {i+1}"), 16.0, tok["ink"], True), (body, 14.0, tok["muted"], False)], font_name=font_name, align=PP_ALIGN.CENTER, margin_pt=8.0)
            created.append(bc)

    elif kind == "hub_spoke":
        explicit_center = isinstance(spec.get("center"), dict)
        center = spec["center"] if explicit_center else items[0]
        spokes = items if explicit_center else items[1:]
        idx_offset = 0 if explicit_center else 1
        cx, cy = x + w / 2.0, top_y + area_h / 2.0
        cw, ch = min(230.0, w * 0.25), min(116.0, area_h * 0.27)
        sw, sh = min(220.0, w * 0.25), min(98.0, area_h * 0.23)
        rx, ry = w * 0.35, area_h * 0.34
        n = max(1, len(spokes))
        for i, sp in enumerate(spokes):
            ang = -math.pi / 2.0 + (2.0 * math.pi * i / n)
            sx, sy = cx + rx * math.cos(ang), cy + ry * math.sin(ang)
            created.append(_plain_line(cx, cy, sx, sy, tok["accent"], f"{prefix}ray-{i}"))
            active = (i + idx_offset) == hl
            sc = add_card(slide, sx - sw / 2, sy - sh / 2, sw, sh, px, py, fill_hex=tok["accent_tint"] if active else tok["surface"], border_hex=tok["accent"] if active else tok["hairline"], border_pt=2.0 if active else 1.2, name=f"{prefix}spoke-{i}")
            write_lines(sc, [(_clean(sp.get("title") or f"节点 {i+1}"), 15.0, tok["ink"], True), (_clean(sp.get("body") or ""), 14.0, tok["muted"], False)], font_name=font_name, align=PP_ALIGN.CENTER, margin_pt=6.0)
            created.append(sc)
        hc = add_card(slide, cx - cw / 2, cy - ch / 2, cw, ch, px, py, fill_hex=tok["accent"], border_hex=tok["accent"], border_pt=1.0, name=f"{prefix}hub")
        write_lines(hc, [(_clean(center.get("title") or "核心枢纽"), 17.0, tok["on_accent"], True), (_clean(center.get("body") or ""), 14.0, tok["on_accent"], False)], font_name=font_name, align=PP_ALIGN.CENTER, margin_pt=6.0)
        created.append(hc)

    elif kind == "swimlane":
        n = len(items)
        gap_y = 14.0
        lane_h = max(64.0, (area_h - gap_y * (n - 1)) / max(1, n))
        hdr_w = min(190.0, w * 0.20)
        for i, lane in enumerate(items):
            ly = top_y + i * (lane_h + gap_y)
            active = i == hl
            created.append(add_card(slide, x, ly, w, lane_h, px, py, fill_hex=tok["surface_alt"], border_hex=tok["hairline"], border_pt=0.9, name=f"{prefix}lane-{i}"))
            hc = add_card(slide, x, ly, hdr_w, lane_h, px, py, fill_hex=tok["accent"] if active else tok["surface"], border_hex=tok["accent"] if active else tok["hairline"], border_pt=1.2, name=f"{prefix}role-{i}")
            write_lines(hc, [(_clean(lane.get("lane") or lane.get("role") or lane.get("title") or f"泳道 {i+1}"), 15.0, tok["on_accent"] if active else tok["ink"], True)], font_name=font_name, align=PP_ALIGN.CENTER, margin_pt=6.0)
            created.append(hc)
            steps = _as_str_list(lane.get("steps"))
            if steps:
                sx0 = x + hdr_w + 16.0
                avail_w = max(60.0, w - hdr_w - 32.0)
                sgap = min(22.0, avail_w * 0.05) if len(steps) > 1 else 0.0
                sw = max(24.0, (avail_w - sgap * (len(steps) - 1)) / len(steps))
                sh = max(38.0, lane_h - 22.0)
                for j, st in enumerate(steps):
                    sx = sx0 + j * (sw + sgap)
                    sc = add_card(slide, sx, ly + 11.0, sw, sh, px, py, fill_hex=tok["surface"], border_hex=tok["accent"] if active else tok["hairline"], border_pt=1.1, name=f"{prefix}step-{i}-{j}")
                    write_lines(sc, [(st, 14.0, tok["ink"], False)], font_name=font_name, align=PP_ALIGN.CENTER, margin_pt=4.0)
                    created.append(sc)
                    if j + 1 < len(steps):
                        ay = ly + 11.0 + sh / 2.0
                        created.append(add_arrow(slide, sx + sw + 2, ay, sx + sw + sgap - 2, ay, px, py, color_hex=tok["accent"], name=f"{prefix}edge-{i}-{j}"))
            elif lane.get("body"):
                bc = add_card(slide, x + hdr_w + 16.0, ly + 11.0, max(60.0, w - hdr_w - 32.0), max(38.0, lane_h - 22.0), px, py, fill_hex=tok["surface"], border_hex=tok["hairline"], border_pt=0.8, name=f"{prefix}lbody-{i}")
                write_lines(bc, [(_clean(lane["body"]), 14.0, tok["muted"], False)], font_name=font_name, margin_pt=6.0)
                created.append(bc)

    return created
