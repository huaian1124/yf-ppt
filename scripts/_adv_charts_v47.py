#!/usr/bin/env python3
"""yf-ppt v4.7.0 高阶原生图表扩展：桑基流向图 (sankey) 与多维雷达对比图 (radar)。

设计铁律：
1. 规格校验、拓扑分层布局与矢量 SVG 预览 100% 仅依赖 Python 标准库（完整兼容 `python -S`）；
2. 仅在 `add_v47_native_chart` 内延迟导入 `python-pptx`，输出 100% 原生可编辑 OOXML `<a:custGeom>` 矢量形状；
3. 自动遵循 20 套非 Tailwind 策展色板，锁定 `<a:ea>` 中文字体与 >=14pt 可读字号，杜绝标签压带或越界裁切。
"""
from __future__ import annotations

from collections import deque
import math
from typing import Any

from _adv_charts_v33 import (
    _add_textbox as _v33_add_textbox,
    _clear_shadow as _v33_clear_shadow,
    _contrast_ratio,
    _esc,
    _extract_palette,
    _fmt_num,
    _is_finite_num,
    _lerp_hex,
    _nice_max,
    _norm_hex,
    _relative_luminance,
    _sanitize_xml,
)

V47_ADV_CHART_KINDS: tuple[str, ...] = ("sankey", "radar")
_EMU_PER_INCH = 914400.0


def _pick_series_colors(tok: dict[str, Any], pal: dict[str, str], count: int) -> list[str]:
    """从策展色板提取低饱和高区分度多系列色，避免暗底发闷或浅底过曝。"""
    surface = pal["surface"]
    is_dark = _relative_luminance(surface) < 0.25
    raw_series = [_norm_hex(c, "") for c in (tok.get("series") or ())]
    base_pool = [c for c in raw_series if c]
    fallbacks = (
        ["8FB3D9", "D8A468", "6FB8A5", "C98986", "A99CD4", "9BB38A"]
        if is_dark
        else ["2A5684", "B45A32", "236E61", "8C4A6E", "6E6254", "4B6B3B"]
    )
    out: list[str] = []
    for cand in [*base_pool, pal["accent"], *fallbacks]:
        c = _norm_hex(cand, "")
        if not c or c in out:
            continue
        # 若与背景色对比度过低（< 2.4），朝反极性柔和提亮/压深，确保流向带和雷达边线一眼清晰
        if _contrast_ratio(surface, c) < 2.4:
            c = _lerp_hex(c, "EEF2F6" if is_dark else "1A2433", 0.38)
        out.append(c)
        if len(out) >= max(1, count):
            break
    while len(out) < max(1, count):
        out.append(fallbacks[len(out) % len(fallbacks)])
    return out


# ---------------------------------------------------------------------------
# 1. 规格校验（严格 DAG 环路拦截、维度/系列上限与有限正数检查）
# ---------------------------------------------------------------------------


def _compute_sankey_layers(spec: dict[str, Any]) -> tuple[list[dict[str, Any]], list[dict[str, Any]], int]:
    """校验并执行 Kahn 拓扑分层，返回规整后的 (nodes, links, num_layers)。"""
    raw_links = spec.get("links")
    if not isinstance(raw_links, list) or not (1 <= len(raw_links) <= 40):
        raise ValueError("sankey 桑基图需要 1–40 条 links 流向边。")

    explicit_nodes: dict[str, dict[str, Any]] = {}
    raw_nodes = spec.get("nodes")
    if raw_nodes is not None:
        if not isinstance(raw_nodes, list):
            raise ValueError("sankey 的 nodes 必须为列表。")
        for idx, item in enumerate(raw_nodes):
            if not isinstance(item, dict):
                raise ValueError(f"sankey nodes[{idx}] 必须为字典。")
            nid = _sanitize_xml(item.get("id") or item.get("name"))
            if not nid:
                raise ValueError(f"sankey nodes[{idx}] 缺少非空 id。")
            layer = item.get("layer")
            if layer is not None:
                if isinstance(layer, bool) or not isinstance(layer, int) or layer < 0 or layer > 3:
                    raise ValueError(f"sankey 节点 {nid} 的 layer 必须为 0–3 的整数。")
            explicit_nodes[nid] = {
                "id": nid,
                "label": _sanitize_xml(item.get("label") or nid),
                "layer": layer,
                "color": _norm_hex(item.get("color"), "") if item.get("color") else "",
                "order": idx,
            }

    links: list[dict[str, Any]] = []
    node_order: list[str] = list(explicit_nodes.keys())
    adj: dict[str, list[str]] = {}
    indeg: dict[str, int] = {}

    for idx, row in enumerate(raw_links):
        if not isinstance(row, dict):
            raise ValueError(f"sankey links[{idx}] 必须为字典。")
        src = _sanitize_xml(row.get("source"))
        tgt = _sanitize_xml(row.get("target"))
        val = row.get("value")
        if not src or not tgt:
            raise ValueError(f"sankey links[{idx}] 缺少 source 或 target。")
        if src == tgt:
            raise ValueError(f"sankey links[{idx}] 不允许自环（source == target == {src!r}）。")
        if not _is_finite_num(val) or float(val) <= 0.0:
            raise ValueError(f"sankey links[{idx}].value 必须为有限正数（收到 {val!r}）。")
        for nid in (src, tgt):
            if nid not in explicit_nodes:
                explicit_nodes[nid] = {
                    "id": nid,
                    "label": nid,
                    "layer": None,
                    "color": "",
                    "order": len(node_order),
                }
                node_order.append(nid)
            adj.setdefault(nid, [])
            indeg.setdefault(nid, 0)
        adj[src].append(tgt)
        indeg[tgt] += 1
        links.append({"source": src, "target": tgt, "value": float(val)})

    # Kahn 拓扑排序检测有向环并计算最长路径层号
    indeg_work = dict(indeg)
    depth: dict[str, int] = {nid: 0 for nid in explicit_nodes}
    q: deque[str] = deque(nid for nid in node_order if indeg_work.get(nid, 0) == 0)
    visited = 0
    while q:
        u = q.popleft()
        visited += 1
        for v in adj.get(u, ()):
            if depth[u] + 1 > depth[v]:
                depth[v] = depth[u] + 1
            indeg_work[v] -= 1
            if indeg_work[v] == 0:
                q.append(v)

    if visited != len(explicit_nodes):
        raise ValueError("sankey 桑基图存在有向环路（cycle），请拆分为单向无环流向。")

    # 汇总每个节点的总出入流量并定层
    in_sum: dict[str, float] = {nid: 0.0 for nid in explicit_nodes}
    out_sum: dict[str, float] = {nid: 0.0 for nid in explicit_nodes}
    for lk in links:
        out_sum[lk["source"]] += lk["value"]
        in_sum[lk["target"]] += lk["value"]

    nodes_out: list[dict[str, Any]] = []
    max_layer = 0
    for nid in node_order:
        meta = explicit_nodes[nid]
        lyr = meta["layer"] if meta["layer"] is not None else depth[nid]
        max_layer = max(max_layer, lyr)
        nodes_out.append({
            "id": nid,
            "label": meta["label"],
            "layer": lyr,
            "color": meta["color"],
            "order": meta["order"],
            "in_val": in_sum[nid],
            "out_val": out_sum[nid],
            "weight": max(in_sum[nid], out_sum[nid]),
        })

    # 将无出边的末节点自动贴齐最末层（当用户未手工指定 layer 时更符合阅读习惯）
    for nd in nodes_out:
        if explicit_nodes[nd["id"]]["layer"] is None and nd["out_val"] == 0.0 and nd["in_val"] > 0.0:
            nd["layer"] = max_layer

    # 校验所有边均为前向流（source.layer < target.layer）且总层数 2..4
    layer_by_id = {nd["id"]: nd["layer"] for nd in nodes_out}
    for lk in links:
        if layer_by_id[lk["source"]] >= layer_by_id[lk["target"]]:
            raise ValueError(
                f"sankey 边 {lk['source']}→{lk['target']} 须满足 source.layer < target.layer。"
            )
    num_layers = max_layer + 1
    if not (2 <= num_layers <= 4):
        raise ValueError(f"sankey 桑基图层数须在 2–4 层之间（当前 {num_layers} 层）。")

    return nodes_out, links, num_layers


def validate_v47_chart_spec(spec: dict[str, Any]) -> None:
    """严格校验 sankey 与 radar 规格。"""
    kind = str(spec.get("type") or spec.get("kind") or "").strip().lower()
    if kind == "sankey":
        _compute_sankey_layers(spec)
        return

    if kind == "radar":
        axes = spec.get("axes")
        if not isinstance(axes, list) or not (3 <= len(axes) <= 8):
            raise ValueError("radar 多维雷达图需要 3–8 个维度 axes。")
        for idx, ax in enumerate(axes):
            if not _sanitize_xml(ax):
                raise ValueError(f"radar axes[{idx}] 必须为非空文本。")
        series = spec.get("series")
        if not isinstance(series, list) or not (1 <= len(series) <= 3):
            raise ValueError("radar 多维雷达图需要 1–3 组对比系列 series（最多 3 组防视觉杂乱）。")
        for s_idx, s in enumerate(series):
            if not isinstance(s, dict):
                raise ValueError(f"radar series[{s_idx}] 必须为字典。")
            vals = s.get("values")
            if not isinstance(vals, list) or len(vals) != len(axes):
                raise ValueError(f"radar series[{s_idx}].values 长度须与 axes({len(axes)}) 一致。")
            for v_idx, v in enumerate(vals):
                if not _is_finite_num(v) or float(v) < 0.0:
                    raise ValueError(f"radar series[{s_idx}].values[{v_idx}] 必须为有限非负数。")
        max_v = spec.get("max_value")
        if max_v is not None and (not _is_finite_num(max_v) or float(max_v) <= 0.0):
            raise ValueError("radar max_value 必须为有限正数。")
        return

    raise ValueError(f"未知的 v4.7 图表类型: {kind}")


# ---------------------------------------------------------------------------
# 2. 桑基图几何布局与 SVG 渲染（双端共用一套精确坐标）
# ---------------------------------------------------------------------------


def _layout_sankey(
    spec: dict[str, Any],
    tok: dict[str, Any],
    pal: dict[str, str],
    width: float,
    height: float,
) -> dict[str, Any]:
    nodes, links, num_layers = _compute_sankey_layers(spec)
    title = _sanitize_xml(spec.get("title") or "")
    unit = _sanitize_xml(spec.get("unit") or "")

    # 预留清晰文字落位区：首列标签居左外，末列标签居右外，中间列标签在节点上方胶囊
    pad_left = max(168.0, min(232.0, width * 0.22))
    pad_right = max(172.0, min(236.0, width * 0.23))
    pad_top = (76.0 if title else 32.0) + (38.0 if num_layers >= 3 else 16.0)
    pad_bottom = 54.0
    node_w = max(18.0, min(24.0, width * 0.022))

    plot_x0 = pad_left
    plot_x1 = max(plot_x0 + 180.0, width - pad_right)
    plot_y0 = pad_top
    plot_y1 = max(plot_y0 + 140.0, height - pad_bottom)
    avail_h = plot_y1 - plot_y0

    layers: list[list[dict[str, Any]]] = [[] for _ in range(num_layers)]
    for nd in nodes:
        layers[nd["layer"]].append(nd)
    for lyr_nodes in layers:
        lyr_nodes.sort(key=lambda d: (-d["weight"], d["order"]))

    # 统一垂直缩放比，3 层及以上加大节点间距以给中间层顶部标签留出纯净呼吸空间
    node_gap = max(42.0 if num_layers >= 3 else 22.0, min(56.0, avail_h * 0.095))
    min_node_h = 20.0
    scales: list[float] = []
    for lyr_nodes in layers:
        total_w = sum(nd["weight"] for nd in lyr_nodes)
        if total_w > 0:
            usable = max(60.0, avail_h - node_gap * max(0, len(lyr_nodes) - 1))
            scales.append(usable / total_w)
    scale = min(scales) if scales else 1.0

    # 为每个节点分配协调主题色（首层各自配主色，后续层按色板循环或继承显式色）
    color_pool = _pick_series_colors(tok, pal, max(6, len(nodes)))
    color_idx = 0
    for nd in nodes:
        if not nd["color"]:
            nd["color"] = color_pool[color_idx % len(color_pool)]
            color_idx += 1

    # 计算节点矩形坐标
    layer_step_x = (plot_x1 - plot_x0 - node_w) / max(1, num_layers - 1)
    node_rects: dict[str, dict[str, Any]] = {}
    for lyr_i, lyr_nodes in enumerate(layers):
        nx = plot_x0 + lyr_i * layer_step_x
        heights = [max(min_node_h, nd["weight"] * scale) for nd in lyr_nodes]
        total_h = sum(heights) + node_gap * max(0, len(lyr_nodes) - 1)
        if total_h > avail_h and total_h > 0:
            shrink = avail_h / total_h
            heights = [h_i * shrink for h_i in heights]
            eff_gap = node_gap * shrink
            total_h = avail_h
        else:
            eff_gap = node_gap
        cur_y = plot_y0 + (avail_h - total_h) * 0.5
        for nd, nh in zip(lyr_nodes, heights):
            node_rects[nd["id"]] = {
                **nd,
                "x": nx,
                "y": cur_y,
                "w": node_w,
                "h": nh,
                "cy": cur_y + nh * 0.5,
            }
            cur_y += nh + eff_gap

    # 为每条边按目标/源垂直重心排序，最大程度减少流向带交叉
    src_links: dict[str, list[dict[str, Any]]] = {nid: [] for nid in node_rects}
    tgt_links: dict[str, list[dict[str, Any]]] = {nid: [] for nid in node_rects}
    for lk in links:
        src_links[lk["source"]].append(lk)
        tgt_links[lk["target"]].append(lk)

    for nid, lks in src_links.items():
        lks.sort(key=lambda lk: node_rects[lk["target"]]["cy"])
    for nid, lks in tgt_links.items():
        lks.sort(key=lambda lk: node_rects[lk["source"]]["cy"])

    src_slices: dict[int, tuple[float, float]] = {}
    for nid, lks in src_links.items():
        nr = node_rects[nid]
        tot = sum(lk["value"] for lk in lks)
        if tot <= 0:
            continue
        cy = nr["y"]
        for lk in lks:
            dh = nr["h"] * (lk["value"] / tot)
            src_slices[id(lk)] = (cy, cy + dh)
            cy += dh

    tgt_slices: dict[int, tuple[float, float]] = {}
    for nid, lks in tgt_links.items():
        nr = node_rects[nid]
        tot = sum(lk["value"] for lk in lks)
        if tot <= 0:
            continue
        cy = nr["y"]
        for lk in lks:
            dh = nr["h"] * (lk["value"] / tot)
            tgt_slices[id(lk)] = (cy, cy + dh)
            cy += dh

    ribbons: list[dict[str, Any]] = []
    for lk in links:
        sr = node_rects[lk["source"]]
        tr = node_rects[lk["target"]]
        sy0, sy1 = src_slices[id(lk)]
        ty0, ty1 = tgt_slices[id(lk)]
        # 左右两端微内嵌 2px 进入节点矩形下层，彻底消除圆角与流带交界处的白色楔形空隙
        x0 = sr["x"] + sr["w"] - 2.0
        x1 = tr["x"] + 2.0
        dx = max(10.0, x1 - x0)
        cx0 = x0 + dx * 0.46
        cx1 = x1 - dx * 0.46
        ribbons.append({
            "source": lk["source"],
            "target": lk["target"],
            "value": lk["value"],
            "color": sr["color"],
            "x0": x0,
            "x1": x1,
            "xm": (x0 + x1) * 0.5,
            "cx0": cx0,
            "cx1": cx1,
            "sy0": sy0,
            "sy1": sy1,
            "ty0": ty0,
            "ty1": ty1,
        })

    return {
        "title": title,
        "unit": unit,
        "num_layers": num_layers,
        "nodes": list(node_rects.values()),
        "ribbons": ribbons,
        "plot": (plot_x0, plot_y0, plot_x1, plot_y1),
        "total_flow": sum(nd["weight"] for nd in layers[0]) if layers else 0.0,
    }


def _render_sankey_svg(spec: dict[str, Any], tok: dict[str, Any], pal: dict[str, str], width: float, height: float) -> str:
    layout = _layout_sankey(spec, tok, pal, width, height)
    is_dark = _relative_luminance(pal["surface"]) < 0.25
    ribbon_opacity = 0.44 if is_dark else 0.36
    parts: list[str] = [
        f'<rect x="0" y="0" width="{width:.1f}" height="{height:.1f}" rx="10" fill="#{pal["surface"]}" stroke="#{pal["hairline"]}" stroke-width="1"/>'
    ]
    if layout["title"]:
        parts.append(
            f'<text x="28" y="42" fill="#{pal["ink"]}" font-size="22" font-weight="700">{_esc(layout["title"])}</text>'
        )

    # 先绘三次贝塞尔流向带
    for rb in layout["ribbons"]:
        d = (
            f"M {rb['x0']:.1f},{rb['sy0']:.1f} "
            f"C {rb['cx0']:.1f},{rb['sy0']:.1f} {rb['cx1']:.1f},{rb['ty0']:.1f} {rb['x1']:.1f},{rb['ty0']:.1f} "
            f"L {rb['x1']:.1f},{rb['ty1']:.1f} "
            f"C {rb['cx1']:.1f},{rb['ty1']:.1f} {rb['cx0']:.1f},{rb['sy1']:.1f} {rb['x0']:.1f},{rb['sy1']:.1f} Z"
        )
        parts.append(f'<path d="{d}" fill="#{rb["color"]}" fill-opacity="{ribbon_opacity:.2f}"/>')

    # 再绘节点矩形与外置高对比文字标注
    num_layers = layout["num_layers"]
    unit = layout["unit"]
    total_flow = max(1e-9, layout["total_flow"])
    for nd in layout["nodes"]:
        parts.append(
            f'<rect x="{nd["x"]:.1f}" y="{nd["y"]:.1f}" width="{nd["w"]:.1f}" height="{nd["h"]:.1f}" '
            f'rx="3" fill="#{nd["color"]}"/>'
        )
        val_txt = _fmt_num(nd["weight"], None, unit)
        pct = nd["weight"] / total_flow * 100.0
        sub_txt = f"{val_txt} · {pct:.0f}%"
        if nd["layer"] == 0:
            lx = nd["x"] - 12.0
            parts.append(
                f'<text x="{lx:.1f}" y="{nd["cy"] - 3:.1f}" text-anchor="end" fill="#{pal["ink"]}" font-size="15" font-weight="700">{_esc(nd["label"])}</text>'
            )
            parts.append(
                f'<text x="{lx:.1f}" y="{nd["cy"] + 16:.1f}" text-anchor="end" fill="#{pal["muted"]}" font-size="13" font-weight="600">{_esc(sub_txt)}</text>'
            )
        elif nd["layer"] == num_layers - 1:
            lx = nd["x"] + nd["w"] + 12.0
            parts.append(
                f'<text x="{lx:.1f}" y="{nd["cy"] - 3:.1f}" text-anchor="start" fill="#{pal["ink"]}" font-size="15" font-weight="700">{_esc(nd["label"])}</text>'
            )
            parts.append(
                f'<text x="{lx:.1f}" y="{nd["cy"] + 16:.1f}" text-anchor="start" fill="#{pal["muted"]}" font-size="13" font-weight="600">{_esc(sub_txt)}</text>'
            )
        else:
            cx = nd["x"] + nd["w"] * 0.5
            parts.append(
                f'<text x="{cx:.1f}" y="{nd["y"] - 10:.1f}" text-anchor="middle" fill="#{pal["ink"]}" font-size="14" font-weight="700">{_esc(nd["label"])} ({_esc(val_txt)})</text>'
            )

    return (
        f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {width:.0f} {height:.0f}" '
        f'style="width:100%;height:100%;display:block;" role="img" aria-label="{_esc(layout["title"] or "桑基流向图")}">'
        + "".join(parts)
        + "</svg>"
    )


# ---------------------------------------------------------------------------
# 3. 多维雷达对比图几何布局与 SVG 渲染
# ---------------------------------------------------------------------------


def _layout_radar(
    spec: dict[str, Any],
    tok: dict[str, Any],
    pal: dict[str, str],
    width: float,
    height: float,
) -> dict[str, Any]:
    axes = [_sanitize_xml(a) for a in spec["axes"]]
    n_axes = len(axes)
    series_raw = spec["series"]
    unit = _sanitize_xml(spec.get("unit") or "")
    title = _sanitize_xml(spec.get("title") or "")

    all_vals = [float(v) for s in series_raw for v in s["values"]]
    raw_max = float(spec["max_value"]) if spec.get("max_value") is not None else _nice_max(max(all_vals) if all_vals else 100.0)
    max_val = max(1e-6, raw_max)

    top_pad = 96.0 if title else 56.0
    bot_pad = 72.0
    side_pad = max(168.0, width * 0.19)
    radius = max(72.0, min((width - 2.0 * side_pad) * 0.45, (height - top_pad - bot_pad) * 0.41))
    cx = width * 0.5
    cy = top_pad + (height - top_pad - bot_pad) * 0.52

    angles = [-math.pi * 0.5 + (2.0 * math.pi * i / n_axes) for i in range(n_axes)]
    ring_ratios = (0.25, 0.50, 0.75, 1.0)
    rings = [
        [(cx + radius * r * math.cos(a), cy + radius * r * math.sin(a)) for a in angles]
        for r in ring_ratios
    ]

    colors = _pick_series_colors(tok, pal, len(series_raw))
    series_out: list[dict[str, Any]] = []
    for idx, s in enumerate(series_raw):
        col = _norm_hex(s.get("color"), "") or colors[idx]
        vals = [float(v) for v in s["values"]]
        pts = [
            (
                cx + radius * min(1.0, max(0.0, v / max_val)) * math.cos(a),
                cy + radius * min(1.0, max(0.0, v / max_val)) * math.sin(a),
            )
            for v, a in zip(vals, angles)
        ]
        series_out.append({
            "name": _sanitize_xml(s.get("name") or f"系列 {idx + 1}"),
            "color": col,
            "values": vals,
            "points": pts,
        })

    axis_labels: list[dict[str, Any]] = []
    label_r = radius + max(24.0, min(36.0, radius * 0.16))
    for i, (ax_name, ang) in enumerate(zip(axes, angles)):
        cos_a, sin_a = math.cos(ang), math.sin(ang)
        lx = cx + label_r * cos_a
        ly = cy + label_r * sin_a
        if abs(cos_a) < 0.22:
            align = "center"
        elif cos_a > 0:
            align = "left"
        else:
            align = "right"
        axis_labels.append({
            "label": ax_name,
            "x": lx,
            "y": ly,
            "align": align,
            "sin": sin_a,
            "end_x": cx + radius * cos_a,
            "end_y": cy + radius * sin_a,
            "top_val": series_out[0]["values"][i] if series_out else 0.0,
        })

    return {
        "title": title,
        "unit": unit,
        "cx": cx,
        "cy": cy,
        "radius": radius,
        "max_val": max_val,
        "rings": rings,
        "ring_ratios": ring_ratios,
        "axis_labels": axis_labels,
        "series": series_out,
    }


def _render_radar_svg(spec: dict[str, Any], tok: dict[str, Any], pal: dict[str, str], width: float, height: float) -> str:
    layout = _layout_radar(spec, tok, pal, width, height)
    is_dark = _relative_luminance(pal["surface"]) < 0.25
    parts: list[str] = [
        f'<rect x="0" y="0" width="{width:.1f}" height="{height:.1f}" rx="10" fill="#{pal["surface"]}" stroke="#{pal["hairline"]}" stroke-width="1"/>'
    ]
    if layout["title"]:
        parts.append(
            f'<text x="28" y="42" fill="#{pal["ink"]}" font-size="22" font-weight="700">{_esc(layout["title"])}</text>'
        )

    # 顶部右上角横向图例（按 CJK/ASCII 宽度精确计算防折行孤字）
    def _est_text_w(txt: str, font_px: float = 15.0) -> float:
        w_acc = 0.0
        for ch in txt:
            w_acc += font_px * (1.12 if ord(ch) > 127 else 0.62)
        return w_acc

    lx_cur = width - 28.0
    for s in reversed(layout["series"]):
        est_w = max(84.0, _est_text_w(s["name"], 15.0) + 32.0)
        lx_start = lx_cur - est_w
        parts.append(f'<circle cx="{lx_start + 8:.1f}" cy="36" r="5.5" fill="#{s["color"]}"/>')
        parts.append(
            f'<text x="{lx_start + 20:.1f}" y="41" fill="#{pal["ink"]}" font-size="14" font-weight="600">{_esc(s["name"])}</text>'
        )
        lx_cur = lx_start - 16.0

    # 同心多边形参考网与轴线
    for r_idx, ring in enumerate(layout["rings"]):
        pts_str = " ".join(f"{x:.1f},{y:.1f}" for x, y in ring)
        sw = "1.3" if r_idx == len(layout["rings"]) - 1 else "0.9"
        dash = "" if r_idx == len(layout["rings"]) - 1 else ' stroke-dasharray="4 4"'
        parts.append(f'<polygon points="{pts_str}" fill="none" stroke="#{pal["hairline"]}" stroke-width="{sw}"{dash}/>')

    cx, cy = layout["cx"], layout["cy"]
    for ax in layout["axis_labels"]:
        parts.append(
            f'<line x1="{cx:.1f}" y1="{cy:.1f}" x2="{ax["end_x"]:.1f}" y2="{ax["end_y"]:.1f}" '
            f'stroke="#{pal["hairline"]}" stroke-width="1"/>'
        )

    # 仅在 50% 和 100% 圈标注精炼刻度
    for ratio in (0.5, 1.0):
        tick_y = cy - layout["radius"] * ratio
        tick_val = _fmt_num(layout["max_val"] * ratio, None, "")
        parts.append(
            f'<text x="{cx + 6:.1f}" y="{tick_y + 4:.1f}" fill="#{pal["muted"]}" font-size="12" font-weight="600">{_esc(tick_val)}</text>'
        )

    # 从次系列到主系列绘制半透明多边形与顶点圆点
    fill_op = 0.24 if is_dark else 0.18
    for s in reversed(layout["series"]):
        pts_str = " ".join(f"{x:.1f},{y:.1f}" for x, y in s["points"])
        parts.append(
            f'<polygon points="{pts_str}" fill="#{s["color"]}" fill-opacity="{fill_op:.2f}" '
            f'stroke="#{s["color"]}" stroke-width="2.4" stroke-linejoin="round"/>'
        )
        for px_i, py_i in s["points"]:
            parts.append(f'<circle cx="{px_i:.1f}" cy="{py_i:.1f}" r="4.2" fill="#{s["color"]}" stroke="#{pal["surface"]}" stroke-width="1.5"/>')

    # 外圈维度标签（附主系列精确数值，读数一目了然）
    anchor_map = {"left": "start", "center": "middle", "right": "end"}
    for ax in layout["axis_labels"]:
        dy = -8.0 if ax["sin"] < -0.6 else (16.0 if ax["sin"] > 0.6 else 5.0)
        val_s = _fmt_num(ax["top_val"], None, "")
        parts.append(
            f'<text x="{ax["x"]:.1f}" y="{ax["y"] + dy:.1f}" text-anchor="{anchor_map[ax["align"]]}" '
            f'fill="#{pal["ink"]}" font-size="15" font-weight="700">{_esc(ax["label"])} · {_esc(val_s)}</text>'
        )

    return (
        f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {width:.0f} {height:.0f}" '
        f'style="width:100%;height:100%;display:block;" role="img" aria-label="{_esc(layout["title"] or "多维雷达对比图")}">'
        + "".join(parts)
        + "</svg>"
    )


def render_v47_chart_svg(
    spec: dict[str, Any],
    tok: dict[str, Any],
    *,
    width: float = 920.0,
    height: float = 520.0,
) -> str:
    """统一分派渲染 sankey / radar 离线 SVG 预览。"""
    validate_v47_chart_spec(spec)
    pal = _extract_palette(tok, spec)
    kind = str(spec.get("type") or spec.get("kind") or "").strip().lower()
    if kind == "sankey":
        return _render_sankey_svg(spec, tok, pal, width, height)
    if kind == "radar":
        return _render_radar_svg(spec, tok, pal, width, height)
    raise ValueError(f"未知的 v4.7 图表类型: {kind}")


# ---------------------------------------------------------------------------
# 4. PPTX 100% 原生可编辑 OOXML <a:custGeom> 矢量写入（延迟导入 python-pptx）
# ---------------------------------------------------------------------------


def _est_cjk_px(text: str, pt: float = 14.0) -> float:
    """按 144 DPI 逻辑画布估算 PowerPoint 中英混排单行宽度，彻底杜绝标签与图例意外折行。"""
    px_per_em = pt * 2.0
    total = 0.0
    for ch in text:
        total += px_per_em * (1.08 if ord(ch) > 127 else 0.62)
    return total


def _make_tb(
    slide: Any,
    x: float,
    y: float,
    w: float,
    h: float,
    text: str,
    font_name: str,
    size_pt: float,
    color_hex: str,
    *,
    bold: bool,
    align: Any,
    name: str,
    helpers: dict[str, Any],
    word_wrap: bool = True,
) -> Any:
    tb = _v33_add_textbox(slide, x, y, w, h, text, size_pt, color_hex, bold, font_name, align, helpers)
    tb.name = name
    tb.text_frame.word_wrap = word_wrap
    return tb


def _add_custgeom_shape(
    slide: Any,
    *,
    left_emu: int,
    top_emu: int,
    width_emu: int,
    height_emu: int,
    path_xml: str,
    fill_hex: str | None,
    fill_alpha_pct: float = 100.0,
    line_hex: str | None = None,
    line_pt: float = 0.0,
    dashed: bool = False,
    name: str = "adv-v47-geom",
    helpers: dict[str, Any] | None = None,
) -> Any:
    """在幻灯片直接构造原生可编辑 OOXML <a:custGeom> 矢量形状（零外部栅格、零阴影）。"""
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.oxml import parse_xml
    from pptx.oxml.ns import nsdecls, qn

    w_emu = max(12700, int(width_emu))
    h_emu = max(12700, int(height_emu))
    shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, int(left_emu), int(top_emu), w_emu, h_emu)
    shp.name = name
    _v33_clear_shadow(helpers or {}, shp)

    spPr = shp._element.spPr
    for old_tag in ("a:prstGeom", "a:custGeom", "a:solidFill", "a:noFill", "a:gradFill", "a:ln", "a:effectLst"):
        old = spPr.find(qn(old_tag))
        if old is not None:
            spPr.remove(old)

    cust_geom = parse_xml(
        f'<a:custGeom {nsdecls("a")}>'
        f"<a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l=\"l\" t=\"t\" r=\"r\" b=\"b\"/>"
        f'<a:pathLst><a:path w="100000" h="100000">{path_xml}</a:path></a:pathLst>'
        f"</a:custGeom>"
    )
    spPr.append(cust_geom)

    if fill_hex:
        alpha_val = max(1000, min(100000, int(round(fill_alpha_pct * 1000.0))))
        fill_el = parse_xml(
            f'<a:solidFill {nsdecls("a")}>'
            f'<a:srgbClr val="{_norm_hex(fill_hex, "2A5684")}">'
            f'<a:alpha val="{alpha_val}"/>'
            f"</a:srgbClr></a:solidFill>"
        )
        spPr.append(fill_el)
    else:
        spPr.append(parse_xml(f'<a:noFill {nsdecls("a")}/>'))

    if line_hex and line_pt > 0.0:
        w_ln = max(6350, int(round(line_pt * 12700)))
        dash_xml = '<a:prstDash val="sysDash"/>' if dashed else ""
        ln_el = parse_xml(
            f'<a:ln {nsdecls("a")} w="{w_ln}" cap="rnd">'
            f'<a:solidFill><a:srgbClr val="{_norm_hex(line_hex, "8A857C")}"/></a:solidFill>'
            f"{dash_xml}<a:round/></a:ln>"
        )
        spPr.append(ln_el)
    else:
        spPr.append(parse_xml(f'<a:ln {nsdecls("a")}><a:noFill/></a:ln>'))

    spPr.append(parse_xml(f'<a:effectLst {nsdecls("a")}/>'))
    return shp


def _norm_coord(v: float, origin: float, span: float) -> int:
    if span <= 1e-6:
        return 0
    return max(0, min(100000, int(round(((v - origin) / span) * 100000.0))))


def add_v47_native_chart(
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
    """在幻灯片中以 100% 原生可编辑形状构建 sankey / radar 高阶图表。"""
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.enum.text import PP_ALIGN
    from pptx.util import Emu, Inches, Pt

    validate_v47_chart_spec(spec)
    h_map: dict[str, Any] = helpers if isinstance(helpers, dict) else {}
    pal = _extract_palette(tok, spec)
    is_dark = _relative_luminance(pal["surface"]) < 0.25
    cid = _sanitize_xml(spec.get("id") or kind)
    prefix = f"advv47-{cid}-"
    created: list[Any] = []

    # 转为统一虚拟逻辑画布像素（基于传入的 144 DPI 盒尺寸），与 SVG 布局 1:1 严格对齐
    px_scale_x = px if px > 0 else 6350.0
    px_scale_y = py if py > 0 else 6350.0
    box_x_emu = x_in * _EMU_PER_INCH
    box_y_emu = y_in * _EMU_PER_INCH
    box_w_px = max(320.0, (w_in * _EMU_PER_INCH) / px_scale_x)
    box_h_px = max(220.0, (h_in * _EMU_PER_INCH) / px_scale_y)

    def _to_emu_x(lx: float) -> int:
        return int(round(box_x_emu + lx * px_scale_x))

    def _to_emu_y(ly: float) -> int:
        return int(round(box_y_emu + ly * px_scale_y))

    def _to_emu_w(lw: float) -> int:
        return max(12700, int(round(lw * px_scale_x)))

    def _to_emu_h(lh: float) -> int:
        return max(12700, int(round(lh * px_scale_y)))

    # 卡片底板（柔和发丝描边，无阴影）
    bg_card = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        Emu(int(round(box_x_emu))),
        Emu(int(round(box_y_emu))),
        Emu(int(round(w_in * _EMU_PER_INCH))),
        Emu(int(round(h_in * _EMU_PER_INCH))),
    )
    bg_card.name = f"{prefix}surface"
    try:
        bg_card.adjustments[0] = 0.025
    except Exception:
        pass
    bg_card.fill.solid()
    bg_card.fill.fore_color.rgb = RGBColor.from_string(pal["surface"])
    bg_card.line.color.rgb = RGBColor.from_string(pal["hairline"])
    bg_card.line.width = Pt(0.8)
    _v33_clear_shadow(h_map, bg_card)
    created.append(bg_card)

    if kind == "sankey":
        layout = _layout_sankey(spec, tok, pal, box_w_px, box_h_px)
        if layout["title"]:
            created.append(
                _make_tb(
                    slide,
                    x_in + 0.18,
                    y_in + 0.10,
                    max(2.0, w_in - 0.36),
                    0.40,
                    layout["title"],
                    font_name,
                    16.0,
                    pal["ink"],
                    bold=True,
                    align=PP_ALIGN.LEFT,
                    name=f"{prefix}title",
                    helpers=h_map,
                )
            )

        ribbon_alpha = 44.0 if is_dark else 36.0
        for r_idx, rb in enumerate(layout["ribbons"]):
            bx0 = min(rb["x0"], rb["x1"])
            bx1 = max(rb["x0"], rb["x1"])
            by0 = min(rb["sy0"], rb["sy1"], rb["ty0"], rb["ty1"])
            by1 = max(rb["sy0"], rb["sy1"], rb["ty0"], rb["ty1"])
            bw = max(2.0, bx1 - bx0)
            bh = max(2.0, by1 - by0)
            nx0 = _norm_coord(rb["x0"], bx0, bw)
            nx1 = _norm_coord(rb["x1"], bx0, bw)
            ncx0 = _norm_coord(rb["cx0"], bx0, bw)
            ncx1 = _norm_coord(rb["cx1"], bx0, bw)
            nsy0 = _norm_coord(rb["sy0"], by0, bh)
            nsy1 = _norm_coord(rb["sy1"], by0, bh)
            nty0 = _norm_coord(rb["ty0"], by0, bh)
            nty1 = _norm_coord(rb["ty1"], by0, bh)
            path_xml = (
                f'<a:moveTo><a:pt x="{nx0}" y="{nsy0}"/></a:moveTo>'
                f'<a:cubicBezTo><a:pt x="{ncx0}" y="{nsy0}"/><a:pt x="{ncx1}" y="{nty0}"/><a:pt x="{nx1}" y="{nty0}"/></a:cubicBezTo>'
                f'<a:lnTo><a:pt x="{nx1}" y="{nty1}"/></a:lnTo>'
                f'<a:cubicBezTo><a:pt x="{ncx1}" y="{nty1}"/><a:pt x="{ncx0}" y="{nsy1}"/><a:pt x="{nx0}" y="{nsy1}"/></a:cubicBezTo>'
                f"<a:close/>"
            )
            created.append(
                _add_custgeom_shape(
                    slide,
                    left_emu=_to_emu_x(bx0),
                    top_emu=_to_emu_y(by0),
                    width_emu=_to_emu_w(bw),
                    height_emu=_to_emu_h(bh),
                    path_xml=path_xml,
                    fill_hex=rb["color"],
                    fill_alpha_pct=ribbon_alpha,
                    name=f"{prefix}ribbon-{r_idx}",
                    helpers=h_map,
                )
            )

        num_layers = layout["num_layers"]
        unit = layout["unit"]
        total_flow = max(1e-9, layout["total_flow"])
        for n_idx, nd in enumerate(layout["nodes"]):
            bar = slide.shapes.add_shape(
                MSO_SHAPE.ROUNDED_RECTANGLE,
                Emu(_to_emu_x(nd["x"])),
                Emu(_to_emu_y(nd["y"])),
                Emu(_to_emu_w(nd["w"])),
                Emu(_to_emu_h(nd["h"])),
            )
            bar.name = f"{prefix}node-{n_idx}"
            try:
                bar.adjustments[0] = 0.08
            except Exception:
                pass
            bar.fill.solid()
            bar.fill.fore_color.rgb = RGBColor.from_string(nd["color"])
            bar.line.fill.background()
            _v33_clear_shadow(h_map, bar)
            created.append(bar)

            val_txt = _fmt_num(nd["weight"], None, unit)
            pct = nd["weight"] / total_flow * 100.0
            if nd["layer"] == 0:
                tw_px = max(144.0, nd["x"] - 18.0)
                tx_in = (box_x_emu + 8.0 * px_scale_x) / _EMU_PER_INCH
                ty_px = max(56.0, min(box_h_px - 74.0, nd["cy"] - 28.0))
                ty_in = (box_y_emu + ty_px * px_scale_y) / _EMU_PER_INCH
                created.append(
                    _make_tb(
                        slide,
                        tx_in,
                        ty_in,
                        (tw_px * px_scale_x) / _EMU_PER_INCH,
                        0.48,
                        f"{nd['label']}\n{val_txt} · {pct:.0f}%",
                        font_name,
                        14.0,
                        pal["ink"],
                        bold=False,
                        align=PP_ALIGN.RIGHT,
                        name=f"{prefix}nlabel-{n_idx}",
                        helpers=h_map,
                        word_wrap=False,
                    )
                )
            elif nd["layer"] == num_layers - 1:
                tx_px = nd["x"] + nd["w"] + 12.0
                tw_px = max(144.0, box_w_px - tx_px - 8.0)
                tx_in = (box_x_emu + tx_px * px_scale_x) / _EMU_PER_INCH
                ty_px = max(56.0, min(box_h_px - 74.0, nd["cy"] - 28.0))
                ty_in = (box_y_emu + ty_px * px_scale_y) / _EMU_PER_INCH
                created.append(
                    _make_tb(
                        slide,
                        tx_in,
                        ty_in,
                        (tw_px * px_scale_x) / _EMU_PER_INCH,
                        0.48,
                        f"{nd['label']}\n{val_txt} · {pct:.0f}%",
                        font_name,
                        14.0,
                        pal["ink"],
                        bold=False,
                        align=PP_ALIGN.LEFT,
                        name=f"{prefix}nlabel-{n_idx}",
                        helpers=h_map,
                        word_wrap=False,
                    )
                )
            else:
                # 中间列节点：单行胶囊标签底板置于节点正上方，彻底防止压带与数字-单位断行
                pill_txt = f"{nd['label']} · {val_txt}"
                tw_px = max(168.0, min(260.0, _est_cjk_px(pill_txt, 14.0) + 28.0))
                th_px = 34.0
                tx_px = max(16.0, min(box_w_px - tw_px - 16.0, nd["x"] + nd["w"] * 0.5 - tw_px * 0.5))
                ty_px = max(54.0, nd["y"] - th_px - 6.0)
                pill = slide.shapes.add_shape(
                    MSO_SHAPE.ROUNDED_RECTANGLE,
                    Emu(_to_emu_x(tx_px)),
                    Emu(_to_emu_y(ty_px)),
                    Emu(_to_emu_w(tw_px)),
                    Emu(_to_emu_h(th_px)),
                )
                pill.name = f"{prefix}npill-{n_idx}"
                try:
                    pill.adjustments[0] = 0.28
                except Exception:
                    pass
                pill.fill.solid()
                pill.fill.fore_color.rgb = RGBColor.from_string(pal["surface"])
                pill.line.color.rgb = RGBColor.from_string(pal["hairline"])
                pill.line.width = Pt(0.75)
                _v33_clear_shadow(h_map, pill)
                created.append(pill)
                created.append(
                    _make_tb(
                        slide,
                        (box_x_emu + tx_px * px_scale_x) / _EMU_PER_INCH,
                        (box_y_emu + (ty_px + 2.0) * px_scale_y) / _EMU_PER_INCH,
                        (tw_px * px_scale_x) / _EMU_PER_INCH,
                        0.26,
                        pill_txt,
                        font_name,
                        14.0,
                        pal["ink"],
                        bold=True,
                        align=PP_ALIGN.CENTER,
                        name=f"{prefix}nlabel-{n_idx}",
                        helpers=h_map,
                        word_wrap=False,
                    )
                )
        return created

    # radar 多维雷达对比图
    layout = _layout_radar(spec, tok, pal, box_w_px, box_h_px)
    if layout["title"]:
        created.append(
            _make_tb(
                slide,
                x_in + 0.18,
                y_in + 0.10,
                max(2.0, w_in * 0.54),
                0.40,
                layout["title"],
                font_name,
                16.0,
                pal["ink"],
                bold=True,
                align=PP_ALIGN.LEFT,
                name=f"{prefix}title",
                helpers=h_map,
            )
        )

    # 右上角横向图例（精确估算中英宽度 + 禁用折行，杜绝孤字掉行）
    lx_cur = box_w_px - 22.0
    for s_idx, s in enumerate(reversed(layout["series"])):
        text_w = _est_cjk_px(s["name"], 14.0)
        est_w = max(112.0, text_w + 38.0)
        lx_start = lx_cur - est_w
        dot = slide.shapes.add_shape(
            MSO_SHAPE.OVAL,
            Emu(_to_emu_x(lx_start)),
            Emu(_to_emu_y(24.0)),
            Emu(_to_emu_w(12.0)),
            Emu(_to_emu_h(12.0)),
        )
        dot.name = f"{prefix}leg-dot-{s_idx}"
        dot.fill.solid()
        dot.fill.fore_color.rgb = RGBColor.from_string(s["color"])
        dot.line.fill.background()
        _v33_clear_shadow(h_map, dot)
        created.append(dot)
        created.append(
            _make_tb(
                slide,
                (box_x_emu + (lx_start + 18.0) * px_scale_x) / _EMU_PER_INCH,
                (box_y_emu + 14.0 * px_scale_y) / _EMU_PER_INCH,
                ((est_w - 14.0) * px_scale_x) / _EMU_PER_INCH,
                0.32,
                s["name"],
                font_name,
                14.0,
                pal["ink"],
                bold=True,
                align=PP_ALIGN.LEFT,
                name=f"{prefix}leg-txt-{s_idx}",
                helpers=h_map,
                word_wrap=False,
            )
        )
        lx_cur = lx_start - 18.0

    def _emit_polygon(pts: list[tuple[float, float]], **kw: Any) -> Any:
        xs = [p[0] for p in pts]
        ys = [p[1] for p in pts]
        bx0, bx1 = min(xs), max(xs)
        by0, by1 = min(ys), max(ys)
        bw = max(2.0, bx1 - bx0)
        bh = max(2.0, by1 - by0)
        segs: list[str] = []
        for idx_p, (px_p, py_p) in enumerate(pts):
            nx = _norm_coord(px_p, bx0, bw)
            ny = _norm_coord(py_p, by0, bh)
            segs.append(
                f'<a:moveTo><a:pt x="{nx}" y="{ny}"/></a:moveTo>'
                if idx_p == 0
                else f'<a:lnTo><a:pt x="{nx}" y="{ny}"/></a:lnTo>'
            )
        segs.append("<a:close/>")
        return _add_custgeom_shape(
            slide,
            left_emu=_to_emu_x(bx0),
            top_emu=_to_emu_y(by0),
            width_emu=_to_emu_w(bw),
            height_emu=_to_emu_h(bh),
            path_xml="".join(segs),
            helpers=h_map,
            **kw,
        )

    # 同心多边形参考网格
    for r_idx, ring in enumerate(layout["rings"]):
        is_outer = r_idx == len(layout["rings"]) - 1
        created.append(
            _emit_polygon(
                ring,
                fill_hex=None,
                line_hex=pal["hairline"],
                line_pt=1.2 if is_outer else 0.75,
                dashed=not is_outer,
                name=f"{prefix}ring-{r_idx}",
            )
        )

    # 放射轴线（使用原生连接线）
    from pptx.enum.shapes import MSO_CONNECTOR

    cx_emu = _to_emu_x(layout["cx"])
    cy_emu = _to_emu_y(layout["cy"])
    for a_idx, ax in enumerate(layout["axis_labels"]):
        conn = slide.shapes.add_connector(
            MSO_CONNECTOR.STRAIGHT,
            Emu(cx_emu),
            Emu(cy_emu),
            Emu(_to_emu_x(ax["end_x"])),
            Emu(_to_emu_y(ax["end_y"])),
        )
        conn.name = f"{prefix}axis-{a_idx}"
        conn.line.color.rgb = RGBColor.from_string(pal["hairline"])
        conn.line.width = Pt(0.8)
        _v33_clear_shadow(h_map, conn)
        created.append(conn)

    # 雷达多边形与顶点标记
    fill_alpha = 24.0 if is_dark else 18.0
    for s_idx, s in enumerate(reversed(layout["series"])):
        created.append(
            _emit_polygon(
                s["points"],
                fill_hex=s["color"],
                fill_alpha_pct=fill_alpha,
                line_hex=s["color"],
                line_pt=2.2,
                name=f"{prefix}poly-{s_idx}",
            )
        )
        for p_idx, (vx, vy) in enumerate(s["points"]):
            dot = slide.shapes.add_shape(
                MSO_SHAPE.OVAL,
                Emu(_to_emu_x(vx - 4.5)),
                Emu(_to_emu_y(vy - 4.5)),
                Emu(_to_emu_w(9.0)),
                Emu(_to_emu_h(9.0)),
            )
            dot.name = f"{prefix}pt-{s_idx}-{p_idx}"
            dot.fill.solid()
            dot.fill.fore_color.rgb = RGBColor.from_string(s["color"])
            dot.line.color.rgb = RGBColor.from_string(pal["surface"])
            dot.line.width = Pt(1.0)
            _v33_clear_shadow(h_map, dot)
            created.append(dot)

    # 12 点钟参考轴旁写入 50% / 100% 精炼刻度标尺（水平错开顶点圆点防贴线）
    for t_idx, ratio in enumerate((0.5, 1.0)):
        tick_y = layout["cy"] - layout["radius"] * ratio
        tick_val = _fmt_num(layout["max_val"] * ratio, None, "")
        created.append(
            _make_tb(
                slide,
                (box_x_emu + (layout["cx"] + 16.0) * px_scale_x) / _EMU_PER_INCH,
                (box_y_emu + (tick_y - 10.0) * px_scale_y) / _EMU_PER_INCH,
                0.55,
                0.24,
                tick_val,
                font_name,
                14.0,
                pal["muted"],
                bold=False,
                align=PP_ALIGN.LEFT,
                name=f"{prefix}tick-{t_idx}",
                helpers=h_map,
                word_wrap=False,
            )
        )

    # 外圈维度标签（按象限对齐 + 附主系列分值 + 充裕边距防贴框）
    align_map = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}
    for a_idx, ax in enumerate(layout["axis_labels"]):
        val_s = _fmt_num(ax["top_val"], None, "")
        lbl_txt = f"{ax['label']} · {val_s}"
        tw_px = max(168.0, _est_cjk_px(lbl_txt, 14.0) + 18.0)
        if ax["align"] == "center":
            tx_px = ax["x"] - tw_px * 0.5
        elif ax["align"] == "right":
            tx_px = ax["x"] - tw_px
        else:
            tx_px = ax["x"]
        tx_px = max(16.0, min(box_w_px - tw_px - 16.0, tx_px))
        ty_px = ax["y"] - (32.0 if ax["sin"] < -0.6 else (2.0 if ax["sin"] > 0.6 else 16.0))
        ty_px = max(56.0, min(box_h_px - 42.0, ty_px))
        created.append(
            _make_tb(
                slide,
                (box_x_emu + tx_px * px_scale_x) / _EMU_PER_INCH,
                (box_y_emu + ty_px * px_scale_y) / _EMU_PER_INCH,
                (tw_px * px_scale_x) / _EMU_PER_INCH,
                0.32,
                lbl_txt,
                font_name,
                14.0,
                pal["ink"],
                bold=True,
                align=align_map[ax["align"]],
                name=f"{prefix}axlabel-{a_idx}",
                helpers=h_map,
                word_wrap=False,
            )
        )

    return created
