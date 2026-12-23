"""yf-ppt v4.9.0 五百强与国赛金奖权威原生结构图解布局引擎（3 类新增：strategy_house / quadrant / harvey_matrix）。

网页 SVG 路径 100% 纯 Python 标准库（兼容 python -S），PPTX 路径延迟导入 python-pptx 并构造
100% 原生可编辑 OOXML 矢量形状（含 <a:custGeom> 建筑屋顶与五档矢量哈维球扇形），保障 >=14pt 正文、
<a:ea> 中文字体锁、XML 清洗与边界防重叠。
"""
from __future__ import annotations

from html import escape
import math
import re
from typing import Any

V49_DIAGRAM_KINDS: tuple[str, ...] = (
    "strategy_house",
    "quadrant",
    "harvey_matrix",
)

_XML_CTRL_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")
_HEX_RE = re.compile(r"^[0-9A-Fa-f]{6}$")


def _clean(raw: Any) -> str:
    return _XML_CTRL_RE.sub("", str(raw if raw is not None else ""))


def _norm_hex(raw: str | None, fallback: str = "0B4F8A") -> str:
    s = str(raw or "").strip().lstrip("#").upper()
    if len(s) == 3:
        s = "".join(c * 2 for c in s)
    return s if _HEX_RE.match(s) else fallback.lstrip("#").upper()


def _as_str_list(raw: Any) -> list[str]:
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


def _wrap_units(text: str, max_units: float, max_lines: int = 4) -> list[str]:
    clean = _clean(text).strip()
    if not clean:
        return []
    limit = max(4.0, float(max_units))
    out: list[str] = []
    for para in clean.splitlines():
        p = para.strip()
        if not p:
            continue
        cur: list[str] = []
        width = 0.0
        for ch in p:
            u = 0.56 if ord(ch) < 128 else 1.0
            if cur and width + u > limit:
                out.append("".join(cur))
                cur = [ch]
                width = u
            else:
                cur.append(ch)
                width += u
        if cur:
            out.append("".join(cur))
    if len(out) > max_lines:
        out = out[:max_lines]
        if len(out[-1]) >= 2:
            out[-1] = out[-1][:-1] + "…"
    return out


def _svg_text(
    x: float,
    y: float,
    text: str,
    *,
    size: float,
    fill: str,
    weight: int = 500,
    anchor: str = "start",
) -> str:
    return (
        f'<text x="{x:.1f}" y="{y:.1f}" fill="#{_norm_hex(fill, "181615")}" font-size="{size:.1f}" '
        f'font-weight="{weight}" text-anchor="{anchor}" '
        f'font-family="Noto Sans SC, PingFang SC, Microsoft YaHei, sans-serif">{escape(_clean(text))}</text>'
    )


def _normalize_harvey_score(raw: Any) -> int:
    """将任意输入（0..100 / 0..4 / 0..1 / 字符串百分比）归一至 {0, 25, 50, 75, 100}。"""
    if isinstance(raw, bool):
        return 100 if raw else 0
    if isinstance(raw, str):
        s = raw.strip().rstrip("%").lower()
        mapping = {
            "none": 0, "empty": 0, "low": 25, "quarter": 25,
            "mid": 50, "medium": 50, "half": 50,
            "high": 75, "three_quarter": 75, "full": 100, "lead": 100,
        }
        if s in mapping:
            return mapping[s]
        try:
            val = float(s)
        except ValueError:
            return 0
    elif isinstance(raw, (int, float)) and math.isfinite(raw):
        val = float(raw)
    else:
        return 0
    if val <= 0.0:
        return 0
    if val <= 1.0:
        val *= 100.0
    elif val <= 4.0 and float(val).is_integer():
        val *= 25.0
    pct = max(0.0, min(100.0, val))
    return int(round(pct / 25.0) * 25)


def _resolve_harvey_columns(spec: dict[str, Any]) -> tuple[list[dict[str, Any]], int | None]:
    raw_cols = spec.get("columns")
    cols: list[dict[str, Any]] = []
    hl_col: int | None = None
    if isinstance(raw_cols, list):
        for idx, c in enumerate(raw_cols):
            if isinstance(c, dict):
                title = _clean(c.get("title") or c.get("name") or f"方案 {idx + 1}").strip()
                sub = _clean(c.get("subtitle") or c.get("tag") or "").strip()
                if c.get("highlight") is True and hl_col is None:
                    hl_col = idx
                cols.append({"title": title, "subtitle": sub, "highlight": bool(c.get("highlight"))})
            else:
                cols.append({"title": _clean(c).strip() or f"方案 {idx + 1}", "subtitle": "", "highlight": False})
    if isinstance(spec.get("highlight_col"), int) and not isinstance(spec.get("highlight_col"), bool):
        idx = int(spec["highlight_col"])
        if 0 <= idx < len(cols):
            hl_col = idx
    return cols, hl_col


def validate_v49_diagram_spec(spec: dict[str, Any]) -> None:
    """校验 v4.9.0 新增三类图解（strategy_house / quadrant / harvey_matrix）规格。"""
    diag_id = _clean(spec.get("id") or "v49-diagram").strip() or "v49-diagram"
    kind = str(spec.get("kind") or "").strip().lower()
    items = spec.get("items")
    if not isinstance(items, list) or not items:
        raise ValueError(f"图解 {diag_id} 缺少 items 列表。")

    if kind == "strategy_house":
        if not (2 <= len(items) <= 5):
            raise ValueError(f"战略屋图解 {diag_id} 需包含 2–5 根战略支柱（当前 {len(items)} 根）。")
        return

    if kind == "quadrant":
        if not (2 <= len(items) <= 10):
            raise ValueError(f"二维战略象限图解 {diag_id} 需包含 2–10 个定位实体（当前 {len(items)} 个）。")
        for idx, it in enumerate(items):
            if not isinstance(it, dict):
                raise ValueError(f"象限图解 {diag_id} items[{idx}] 必须为字典。")
            for axis in ("x", "y"):
                val = it.get(axis)
                if not isinstance(val, (int, float)) or isinstance(val, bool) or not math.isfinite(val):
                    raise ValueError(f"象限图解 {diag_id} items[{idx}] 缺少有限数值坐标 {axis}（0–100）。")
        return

    if kind == "harvey_matrix":
        cols, _ = _resolve_harvey_columns(spec)
        if not (2 <= len(cols) <= 5):
            raise ValueError(f"哈维球评估矩阵 {diag_id} 需包含 2–5 个对比列 columns（当前 {len(cols)} 列）。")
        if not (2 <= len(items) <= 7):
            raise ValueError(f"哈维球评估矩阵 {diag_id} 需包含 2–7 个评估维度行 items（当前 {len(items)} 行）。")
        for idx, row in enumerate(items):
            if not isinstance(row, dict):
                raise ValueError(f"哈维球矩阵 {diag_id} items[{idx}] 必须为字典。")
            scores = row.get("scores")
            if not isinstance(scores, list) or len(scores) != len(cols):
                raise ValueError(
                    f"哈维球矩阵 {diag_id} items[{idx}].scores 长度须与 columns({len(cols)}) 一致。"
                )
        return

    raise ValueError(f"不支持的 v4.9 图解类型：{kind}")


# ---------------------------------------------------------------------------
# 通用矢量路径助手（SVG 弧线 + OOXML <a:custGeom> 多边形/扇形）
# ---------------------------------------------------------------------------

def _svg_harvey_ball(
    cx: float,
    cy: float,
    r: float,
    score: int,
    *,
    fill_hex: str,
    ring_hex: str,
    bg_hex: str,
    stroke_w: float = 2.0,
) -> str:
    """输出精确矢量 SVG 哈维球（0 / 25 / 50 / 75 / 100），零字体依赖。"""
    s = _normalize_harvey_score(score)
    fill_c = _norm_hex(fill_hex, "0B4F8A")
    ring_c = _norm_hex(ring_hex, fill_c)
    bg_c = _norm_hex(bg_hex, "FFFFFF")
    out = [
        f'<circle cx="{cx:.1f}" cy="{cy:.1f}" r="{r:.1f}" '
        f'fill="#{bg_c}" stroke="#{ring_c}" stroke-width="{stroke_w:.1f}"/>'
    ]
    if s >= 100:
        out.append(
            f'<circle cx="{cx:.1f}" cy="{cy:.1f}" r="{max(1.0, r - 0.6):.1f}" fill="#{fill_c}"/>'
        )
    elif s > 0:
        ri = max(1.0, r - 0.8)
        angle_rad = math.radians(-90.0 + (s / 100.0) * 360.0)
        ex = cx + ri * math.cos(angle_rad)
        ey = cy + ri * math.sin(angle_rad)
        large_arc = 1 if s > 50 else 0
        out.append(
            f'<path d="M {cx:.2f} {cy:.2f} L {cx:.2f} {cy - ri:.2f} '
            f'A {ri:.2f} {ri:.2f} 0 {large_arc} 1 {ex:.2f} {ey:.2f} Z" fill="#{fill_c}"/>'
        )
    return "".join(out)


def _custgeom_sector_path_xml(score: int) -> str:
    """生成 0..100000 归一化坐标系下顺时针矢量扇形（12 点钟起）的 OOXML 路径。"""
    s = _normalize_harvey_score(score)
    steps = max(12, int(round(36 * (s / 100.0))))
    cx, cy, rad = 50000.0, 50000.0, 48500.0
    segs = [f'<a:moveTo><a:pt x="{int(cx)}" y="{int(cy)}"/></a:moveTo>']
    for i in range(steps + 1):
        deg = -90.0 + (360.0 * (s / 100.0)) * (i / steps)
        ang = math.radians(deg)
        px_i = max(0, min(100000, int(round(cx + rad * math.cos(ang)))))
        py_i = max(0, min(100000, int(round(cy + rad * math.sin(ang)))))
        segs.append(f'<a:lnTo><a:pt x="{px_i}" y="{py_i}"/></a:lnTo>')
    segs.append("<a:close/>")
    return "".join(segs)


def _add_custgeom_shape(
    slide: Any,
    *,
    left_emu: int,
    top_emu: int,
    width_emu: int,
    height_emu: int,
    path_xml: str,
    fill_hex: str | None,
    line_hex: str | None = None,
    line_pt: float = 0.0,
    name: str = "v49-geom",
    clear_shadow: Any = None,
) -> Any:
    """在幻灯片直接构造原生可编辑 OOXML <a:custGeom> 矢量形状（零光栅、零阴影）。"""
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.oxml import parse_xml
    from pptx.oxml.ns import nsdecls, qn

    shp = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        int(left_emu),
        int(top_emu),
        max(12700, int(width_emu)),
        max(12700, int(height_emu)),
    )
    shp.name = name
    if callable(clear_shadow):
        clear_shadow(shp)

    spPr = shp._element.spPr
    for old_tag in ("a:prstGeom", "a:custGeom", "a:solidFill", "a:noFill", "a:gradFill", "a:ln", "a:effectLst"):
        old = spPr.find(qn(old_tag))
        if old is not None:
            spPr.remove(old)

    spPr.append(
        parse_xml(
            f'<a:custGeom {nsdecls("a")}>'
            f'<a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="l" t="t" r="r" b="b"/>'
            f'<a:pathLst><a:path w="100000" h="100000">{path_xml}</a:path></a:pathLst>'
            f"</a:custGeom>"
        )
    )
    if fill_hex:
        spPr.append(
            parse_xml(
                f'<a:solidFill {nsdecls("a")}>'
                f'<a:srgbClr val="{_norm_hex(fill_hex, "0B4F8A")}"/>'
                f"</a:solidFill>"
            )
        )
    else:
        spPr.append(parse_xml(f'<a:noFill {nsdecls("a")}/>'))

    if line_hex and line_pt > 0.0:
        w_ln = max(6350, int(round(line_pt * 12700)))
        spPr.append(
            parse_xml(
                f'<a:ln {nsdecls("a")} w="{w_ln}" cap="rnd">'
                f'<a:solidFill><a:srgbClr val="{_norm_hex(line_hex, "0B4F8A")}"/></a:solidFill>'
                f"<a:round/></a:ln>"
            )
        )
    else:
        spPr.append(parse_xml(f'<a:ln {nsdecls("a")}><a:noFill/></a:ln>'))

    spPr.append(parse_xml(f'<a:effectLst {nsdecls("a")}/>'))
    return shp


# ---------------------------------------------------------------------------
# 共用几何规划（SVG 与 PPTX 严格共享坐标体系）
# ---------------------------------------------------------------------------

def _plan_strategy_house(
    spec: dict[str, Any],
    x: float,
    top_y: float,
    w: float,
    area_h: float,
) -> dict[str, Any]:
    raw_roof = spec.get("roof") or spec.get("vision")
    if isinstance(raw_roof, dict):
        roof_title = _clean(raw_roof.get("title") or raw_roof.get("vision") or "核心战略愿景").strip()
        roof_sub = _clean(raw_roof.get("subtitle") or raw_roof.get("body") or "").strip()
    elif isinstance(raw_roof, str) and raw_roof.strip():
        roof_title = _clean(raw_roof).strip()
        roof_sub = _clean(spec.get("roof_subtitle") or "").strip()
    else:
        roof_title = _clean(spec.get("title") or "集团战略北极星目标").strip()
        roof_sub = _clean(spec.get("roof_subtitle") or "").strip()

    raw_found = spec.get("foundation") if spec.get("foundation") is not None else spec.get("foundations")
    foundations: list[dict[str, str]] = []
    if isinstance(raw_found, dict):
        foundations.append({
            "title": _clean(raw_found.get("title") or "组织与技术使能基座").strip(),
            "body": _clean(raw_found.get("body") or raw_found.get("subtitle") or "").strip(),
        })
    elif isinstance(raw_found, list):
        for f in raw_found[:3]:
            if isinstance(f, dict):
                foundations.append({
                    "title": _clean(f.get("title") or "基础底座").strip(),
                    "body": _clean(f.get("body") or f.get("subtitle") or "").strip(),
                })
            elif _clean(f).strip():
                foundations.append({"title": _clean(f).strip(), "body": ""})
    elif isinstance(raw_found, str) and raw_found.strip():
        foundations.append({"title": _clean(raw_found).strip(), "body": ""})
    if not foundations:
        foundations = [{"title": "数据治理 · 工程平台 · 人才与激励底座", "body": ""}]

    roof_h = max(124.0, min(158.0, area_h * 0.25))
    found_h = max(76.0, min(96.0, area_h * 0.16))
    gap_v = 18.0
    pillar_y = top_y + roof_h + gap_v
    pillar_h = max(150.0, area_h - roof_h - found_h - gap_v * 2.0)
    found_y = pillar_y + pillar_h + gap_v

    items = spec.get("items") or []
    n = max(1, len(items))
    gap_x = 16.0 if n <= 4 else 12.0
    col_w = (w - gap_x * (n - 1)) / n

    pillars: list[dict[str, Any]] = []
    for idx, it in enumerate(items):
        px0 = x + idx * (col_w + gap_x)
        pts = _as_str_list(it.get("points") if it.get("points") is not None else it.get("children"))
        body_txt = _clean(it.get("body") or "").strip()
        if not pts and body_txt:
            pts = [seg.strip() for seg in re.split(r"[；;。\n]+", body_txt) if seg.strip()][:4]
        pillars.append({
            "index": idx,
            "x": px0,
            "y": pillar_y,
            "w": col_w,
            "h": pillar_h,
            "title": _clean(it.get("title") or f"战略支柱 {idx + 1}").strip(),
            "tag": _clean(it.get("tag") or it.get("metric") or f"P{idx + 1}").strip(),
            "points": pts[:4],
        })

    fn_n = len(foundations)
    fn_gap = 14.0
    fn_w = (w - fn_gap * (fn_n - 1)) / fn_n
    found_boxes: list[dict[str, Any]] = []
    for idx, f in enumerate(foundations):
        found_boxes.append({
            "x": x + idx * (fn_w + fn_gap),
            "y": found_y,
            "w": fn_w,
            "h": found_h,
            "title": f["title"],
            "body": f["body"],
        })

    return {
        "roof": {"x": x, "y": top_y, "w": w, "h": roof_h, "title": roof_title, "subtitle": roof_sub},
        "pillars": pillars,
        "foundations": found_boxes,
    }


def _plan_quadrant(
    spec: dict[str, Any],
    x: float,
    top_y: float,
    w: float,
    area_h: float,
    hl: int | None,
) -> dict[str, Any]:
    pad_l = 24.0
    pad_r = 22.0
    pad_t = 48.0
    pad_b = 50.0
    px0 = x + pad_l
    py0 = top_y + pad_t
    pw = max(180.0, w - pad_l - pad_r)
    ph = max(140.0, area_h - pad_t - pad_b)
    mx = px0 + pw / 2.0
    my = py0 + ph / 2.0

    raw_q = spec.get("quadrants")
    q_defaults = {
        "top_left": "高价值 · 待突破",
        "top_right": "核心优势区",
        "bottom_left": "边缘观察区",
        "bottom_right": "红海效率区",
    }
    q_labels = dict(q_defaults)
    if isinstance(raw_q, dict):
        for k in q_defaults:
            if raw_q.get(k):
                q_labels[k] = _clean(raw_q[k]).strip()
    elif isinstance(raw_q, list) and len(raw_q) >= 4:
        q_labels = {
            "top_left": _clean(raw_q[0]).strip() or q_defaults["top_left"],
            "top_right": _clean(raw_q[1]).strip() or q_defaults["top_right"],
            "bottom_left": _clean(raw_q[2]).strip() or q_defaults["bottom_left"],
            "bottom_right": _clean(raw_q[3]).strip() or q_defaults["bottom_right"],
        }

    hl_quad = str(spec.get("highlight_quadrant") or "top_right").strip().lower()
    if hl_quad not in ("top_left", "top_right", "bottom_left", "bottom_right", "none"):
        hl_quad = "top_right"

    nodes: list[dict[str, Any]] = []
    for idx, it in enumerate(spec.get("items") or []):
        xv = max(6.0, min(94.0, float(it.get("x", 50.0))))
        yv = max(6.0, min(94.0, float(it.get("y", 50.0))))
        is_hl = bool(it.get("highlight")) or (hl is not None and idx == hl)
        cx = px0 + (xv / 100.0) * pw
        cy = py0 + (1.0 - yv / 100.0) * ph
        rad = 15.0 if is_hl else 10.5
        place_left = xv >= 66.0
        nodes.append({
            "index": idx,
            "title": _clean(it.get("title") or it.get("label") or f"实体 {idx + 1}").strip(),
            "tag": _clean(it.get("tag") or "").strip(),
            "xv": xv,
            "yv": yv,
            "cx": cx,
            "cy": cy,
            "r": rad,
            "highlight": is_hl,
            "place_left": place_left,
            "label_y": cy,
        })

    # 标签避开水平中轴虚线 + 同侧垂直防碰撞微调
    for nd in nodes:
        if abs(nd["label_y"] - my) < 24.0:
            nd["label_y"] = (my - 28.0) if nd["cy"] <= my else (my + 28.0)
    for side in (False, True):
        group = sorted([n for n in nodes if n["place_left"] is side], key=lambda d: d["label_y"])
        for i in range(1, len(group)):
            prev, cur = group[i - 1], group[i]
            if abs(cur["cx"] - prev["cx"]) < 240.0 and (cur["label_y"] - prev["label_y"]) < 36.0:
                cur["label_y"] = min(py0 + ph - 24.0, prev["label_y"] + 36.0)

    return {
        "px0": px0,
        "py0": py0,
        "pw": pw,
        "ph": ph,
        "mx": mx,
        "my": my,
        "x_label": _clean(spec.get("x_label") or "技术成熟度与产品壁垒 →").strip(),
        "y_label": _clean(spec.get("y_label") or "↑ 商业价值与客户 ROI").strip(),
        "quadrants": q_labels,
        "highlight_quadrant": hl_quad,
        "nodes": nodes,
    }


def _plan_harvey_matrix(
    spec: dict[str, Any],
    x: float,
    top_y: float,
    w: float,
    area_h: float,
) -> dict[str, Any]:
    cols, hl_col = _resolve_harvey_columns(spec)
    rows_raw = spec.get("items") or []
    show_legend = spec.get("legend", True) is not False

    leg_h = 42.0 if show_legend else 0.0
    has_sub_hdr = any(bool(c.get("subtitle")) for c in cols)
    hdr_h = 96.0 if has_sub_hdr else 70.0
    body_h = max(120.0, area_h - hdr_h - leg_h - (10.0 if show_legend else 0.0))
    nrows = max(1, len(rows_raw))
    row_h = body_h / nrows

    dim_w = max(210.0, min(330.0, w * 0.27))
    col_w = (w - dim_w) / max(1, len(cols))

    rows: list[dict[str, Any]] = []
    for r_idx, r in enumerate(rows_raw):
        scores = [_normalize_harvey_score(s) for s in (r.get("scores") or [])]
        raw_vals = r.get("values") or r.get("labels") or []
        vals = [_clean(raw_vals[i]).strip() if i < len(raw_vals) else "" for i in range(len(cols))]
        rows.append({
            "index": r_idx,
            "y": top_y + hdr_h + r_idx * row_h,
            "h": row_h,
            "title": _clean(r.get("dimension") or r.get("title") or f"评估维度 {r_idx + 1}").strip(),
            "note": _clean(r.get("note") or r.get("weight") or "").strip(),
            "scores": scores,
            "values": vals,
        })

    return {
        "x": x,
        "y": top_y,
        "w": w,
        "hdr_h": hdr_h,
        "body_h": body_h,
        "leg_y": top_y + hdr_h + body_h + 10.0,
        "leg_h": leg_h,
        "show_legend": show_legend,
        "dim_w": dim_w,
        "col_w": col_w,
        "cols": cols,
        "hl_col": hl_col,
        "rows": rows,
    }


# ---------------------------------------------------------------------------
# 1. 纯标准库 SVG 渲染器（供离线 HTML 预览，零第三方依赖）
# ---------------------------------------------------------------------------

def render_v49_diagram_svg(
    kind: str,
    spec: dict[str, Any],
    tok: dict[str, str],
    x: float,
    top_y: float,
    w: float,
    area_h: float,
    hl: int | None,
) -> list[str]:
    parts: list[str] = []

    if kind == "strategy_house":
        plan = _plan_strategy_house(spec, x, top_y, w, area_h)
        rf = plan["roof"]
        eave_y = rf["y"] + rf["h"] * 0.34
        pts = (
            f'{rf["x"]:.1f},{rf["y"] + rf["h"]:.1f} '
            f'{rf["x"]:.1f},{eave_y:.1f} '
            f'{rf["x"] + rf["w"] / 2.0:.1f},{rf["y"]:.1f} '
            f'{rf["x"] + rf["w"]:.1f},{eave_y:.1f} '
            f'{rf["x"] + rf["w"]:.1f},{rf["y"] + rf["h"]:.1f}'
        )
        parts.append(f'<polygon points="{pts}" fill="#{tok["accent"]}"/>')
        title_y = rf["y"] + rf["h"] * (0.58 if rf["subtitle"] else 0.72)
        parts.append(_svg_text(rf["x"] + rf["w"] / 2.0, title_y, rf["title"], size=24, fill=tok["on_accent"], weight=700, anchor="middle"))
        if rf["subtitle"]:
            parts.append(_svg_text(rf["x"] + rf["w"] / 2.0, rf["y"] + rf["h"] * 0.84, rf["subtitle"], size=17, fill=tok["on_accent"], weight=500, anchor="middle"))

        for pil in plan["pillars"]:
            active = hl is not None and pil["index"] == hl
            px0, py0, pw, ph = pil["x"], pil["y"], pil["w"], pil["h"]
            fill_c = tok["accent_tint"] if active else tok["surface"]
            stroke_c = tok["accent"] if active else tok["hairline"]
            parts.append(
                f'<rect x="{px0:.1f}" y="{py0:.1f}" width="{pw:.1f}" height="{ph:.1f}" rx="8" '
                f'fill="#{fill_c}" stroke="#{stroke_c}" stroke-width="{2.0 if active else 1.2}"/>'
            )
            parts.append(
                f'<rect x="{px0 + 1:.1f}" y="{py0 + 1:.1f}" width="{pw - 2:.1f}" height="7" rx="3" '
                f'fill="#{tok["accent"] if active else tok["ink"]}"/>'
            )
            parts.append(_svg_text(px0 + 14, py0 + 44, pil["tag"], size=16, fill=tok["accent_text"], weight=700))
            parts.append(_svg_text(px0 + 14, py0 + 82, pil["title"], size=21, fill=tok["ink"], weight=700))
            parts.append(
                f'<line x1="{px0 + 14:.1f}" y1="{py0 + 104:.1f}" x2="{px0 + pw - 14:.1f}" y2="{py0 + 104:.1f}" '
                f'stroke="#{tok["hairline"]}" stroke-width="1"/>'
            )
            cur_y = py0 + 134.0
            max_u = max(7.0, (pw - 30.0) / 17.5)
            for pt_txt in pil["points"]:
                if cur_y > py0 + ph - 18.0:
                    break
                wrapped = _wrap_units(pt_txt, max_u, max_lines=2)
                parts.append(f'<circle cx="{px0 + 22:.1f}" cy="{cur_y - 6:.1f}" r="3.5" fill="#{tok["accent"]}"/>')
                for li, ln in enumerate(wrapped):
                    if cur_y > py0 + ph - 12.0:
                        break
                    parts.append(_svg_text(px0 + 34, cur_y, ln, size=17, fill=tok["muted"] if li > 0 else tok["ink"], weight=400))
                    cur_y += 24.0
                cur_y += 8.0

        for fb in plan["foundations"]:
            fx0, fy0, fw, fh = fb["x"], fb["y"], fb["w"], fb["h"]
            parts.append(
                f'<rect x="{fx0:.1f}" y="{fy0:.1f}" width="{fw:.1f}" height="{fh:.1f}" rx="8" '
                f'fill="#{tok["surface_alt"]}" stroke="#{tok["hairline"]}" stroke-width="1.2"/>'
            )
            parts.append(f'<rect x="{fx0:.1f}" y="{fy0:.1f}" width="7" height="{fh:.1f}" rx="3" fill="#{tok["accent"]}"/>')
            if fb["body"]:
                parts.append(_svg_text(fx0 + 22, fy0 + fh * 0.42, fb["title"], size=19, fill=tok["ink"], weight=700))
                parts.append(_svg_text(fx0 + 22, fy0 + fh * 0.74, fb["body"], size=16, fill=tok["muted"], weight=400))
            else:
                parts.append(_svg_text(fx0 + fw / 2.0, fy0 + fh * 0.58, fb["title"], size=20, fill=tok["ink"], weight=700, anchor="middle"))

    elif kind == "quadrant":
        plan = _plan_quadrant(spec, x, top_y, w, area_h, hl)
        px0, py0, pw, ph, mx, my = plan["px0"], plan["py0"], plan["pw"], plan["ph"], plan["mx"], plan["my"]
        hlq = plan["highlight_quadrant"]
        quad_rects = [
            ("top_left", px0, py0, pw / 2.0, ph / 2.0, px0 + 16, py0 + 28, "start"),
            ("top_right", mx, py0, pw / 2.0, ph / 2.0, px0 + pw - 16, py0 + 28, "end"),
            ("bottom_left", px0, my, pw / 2.0, ph / 2.0, px0 + 16, py0 + ph - 14, "start"),
            ("bottom_right", mx, my, pw / 2.0, ph / 2.0, px0 + pw - 16, py0 + ph - 14, "end"),
        ]
        for qk, qx, qy, qw, qh, lx, ly, anc in quad_rects:
            is_qhl = qk == hlq
            parts.append(
                f'<rect x="{qx:.1f}" y="{qy:.1f}" width="{qw:.1f}" height="{qh:.1f}" '
                f'fill="#{tok["accent_tint"] if is_qhl else tok["surface"]}" '
                f'stroke="#{tok["hairline"]}" stroke-width="1"/>'
            )
            parts.append(
                _svg_text(
                    lx, ly, plan["quadrants"][qk],
                    size=17, fill=tok["accent_text"] if is_qhl else tok["muted"], weight=700, anchor=anc,
                )
            )
        # 十字中线与外框箭头轴
        parts.append(
            f'<line x1="{px0:.1f}" y1="{my:.1f}" x2="{px0 + pw:.1f}" y2="{my:.1f}" '
            f'stroke="#{tok["muted"]}" stroke-width="1.6" stroke-dasharray="6,5"/>'
        )
        parts.append(
            f'<line x1="{mx:.1f}" y1="{py0:.1f}" x2="{mx:.1f}" y2="{py0 + ph:.1f}" '
            f'stroke="#{tok["muted"]}" stroke-width="1.6" stroke-dasharray="6,5"/>'
        )
        parts.append(
            f'<rect x="{px0:.1f}" y="{py0:.1f}" width="{pw:.1f}" height="{ph:.1f}" '
            f'fill="none" stroke="#{tok["ink"]}" stroke-width="1.8"/>'
        )
        # X / Y 轴名（Y 轴单行置于左上角上方，彻底防与象限框重叠）
        parts.append(_svg_text(px0 + pw / 2.0, py0 + ph + 36.0, plan["x_label"], size=18, fill=tok["ink"], weight=700, anchor="middle"))
        parts.append(_svg_text(px0, top_y + 24.0, plan["y_label"], size=18, fill=tok["ink"], weight=700, anchor="start"))

        for nd in plan["nodes"]:
            cx, cy, rad = nd["cx"], nd["cy"], nd["r"]
            if nd["highlight"]:
                parts.append(
                    f'<circle cx="{cx:.1f}" cy="{cy:.1f}" r="{rad + 7.0:.1f}" '
                    f'fill="none" stroke="#{tok["accent"]}" stroke-width="2" stroke-opacity="0.45"/>'
                )
                parts.append(
                    f'<circle cx="{cx:.1f}" cy="{cy:.1f}" r="{rad:.1f}" '
                    f'fill="#{tok["accent"]}" stroke="#{tok["surface"]}" stroke-width="2.5"/>'
                )
            else:
                parts.append(
                    f'<circle cx="{cx:.1f}" cy="{cy:.1f}" r="{rad:.1f}" '
                    f'fill="#{tok["ink"]}" stroke="#{tok["surface"]}" stroke-width="2"/>'
                )
            dx = -(rad + 10.0) if nd["place_left"] else (rad + 10.0)
            anc = "end" if nd["place_left"] else "start"
            lbl = f'{nd["title"]} · {nd["tag"]}' if nd["tag"] else nd["title"]
            parts.append(
                _svg_text(
                    cx + dx, nd["label_y"] + 6.0, lbl,
                    size=19 if nd["highlight"] else 17,
                    fill=tok["accent_text"] if nd["highlight"] else tok["ink"],
                    weight=700 if nd["highlight"] else 600,
                    anchor=anc,
                )
            )

    elif kind == "harvey_matrix":
        plan = _plan_harvey_matrix(spec, x, top_y, w, area_h)
        dim_w, col_w = plan["dim_w"], plan["col_w"]
        hdr_h, body_h = plan["hdr_h"], plan["body_h"]
        hl_col = plan["hl_col"]
        total_tbl_h = hdr_h + body_h

        # 表格外框背景
        parts.append(
            f'<rect x="{x:.1f}" y="{top_y:.1f}" width="{w:.1f}" height="{total_tbl_h:.1f}" rx="10" '
            f'fill="#{tok["surface"]}" stroke="#{tok["hairline"]}" stroke-width="1.2"/>'
        )
        # 表头底色
        parts.append(
            f'<rect x="{x:.1f}" y="{top_y:.1f}" width="{w:.1f}" height="{hdr_h:.1f}" rx="8" '
            f'fill="#{tok["surface_alt"]}"/>'
        )
        parts.append(_svg_text(x + 22, top_y + hdr_h * 0.60, _clean(spec.get("dimension_header") or "核心评估维度"), size=19, fill=tok["ink"], weight=700))

        # 交替行底色 + 分割线
        for r_idx, row in enumerate(plan["rows"]):
            ry, rh = row["y"], row["h"]
            if r_idx % 2 == 1:
                parts.append(
                    f'<rect x="{x + 1:.1f}" y="{ry:.1f}" width="{w - 2:.1f}" height="{rh:.1f}" '
                    f'fill="#{tok["surface_alt"]}" fill-opacity="0.45"/>'
                )
            parts.append(
                f'<line x1="{x:.1f}" y1="{ry:.1f}" x2="{x + w:.1f}" y2="{ry:.1f}" '
                f'stroke="#{tok["hairline"]}" stroke-width="1"/>'
            )

        # 高亮列整列底染 + 实色冠头
        if hl_col is not None:
            hx = x + dim_w + hl_col * col_w
            parts.append(
                f'<rect x="{hx:.1f}" y="{top_y:.1f}" width="{col_w:.1f}" height="{total_tbl_h:.1f}" rx="8" '
                f'fill="#{tok["accent_tint"]}" stroke="#{tok["accent"]}" stroke-width="2.2"/>'
            )
            parts.append(
                f'<rect x="{hx:.1f}" y="{top_y:.1f}" width="{col_w:.1f}" height="{hdr_h:.1f}" rx="8" '
                f'fill="#{tok["accent"]}"/>'
            )

        # 列标题
        for c_idx, col in enumerate(plan["cols"]):
            cx_mid = x + dim_w + (c_idx + 0.5) * col_w
            is_hl = hl_col is not None and c_idx == hl_col
            txt_c = tok["on_accent"] if is_hl else tok["ink"]
            if col["subtitle"]:
                parts.append(_svg_text(cx_mid, top_y + hdr_h * 0.44, col["title"], size=19, fill=txt_c, weight=700, anchor="middle"))
                parts.append(_svg_text(cx_mid, top_y + hdr_h * 0.78, col["subtitle"], size=15, fill=txt_c if is_hl else tok["muted"], weight=500, anchor="middle"))
            else:
                parts.append(_svg_text(cx_mid, top_y + hdr_h * 0.60, col["title"], size=20, fill=txt_c, weight=700, anchor="middle"))

        # 行维度与哈维球单元格
        ball_r = max(12.0, min(17.5, (plan["rows"][0]["h"] if plan["rows"] else 64.0) * 0.25))
        for row in plan["rows"]:
            ry, rh = row["y"], row["h"]
            ymid = ry + rh / 2.0
            if row["note"]:
                parts.append(_svg_text(x + 22, ymid - 4, row["title"], size=19, fill=tok["ink"], weight=700))
                parts.append(_svg_text(x + 22, ymid + 20, row["note"], size=15, fill=tok["muted"], weight=400))
            else:
                parts.append(_svg_text(x + 22, ymid + 7, row["title"], size=19, fill=tok["ink"], weight=700))

            for c_idx, sc in enumerate(row["scores"]):
                is_hl = hl_col is not None and c_idx == hl_col
                cell_x0 = x + dim_w + c_idx * col_w
                val_txt = row["values"][c_idx]
                fill_c = tok["accent"] if is_hl else tok["ink"]
                ring_c = tok["accent"] if is_hl else tok["muted"]
                bg_c = tok["accent_tint"] if is_hl else tok["surface"]
                if val_txt:
                    bx = cell_x0 + max(28.0, col_w * 0.24)
                    parts.append(_svg_harvey_ball(bx, ymid, ball_r, sc, fill_hex=fill_c, ring_hex=ring_c, bg_hex=bg_c))
                    parts.append(
                        _svg_text(
                            bx + ball_r + 12.0, ymid + 6.0, val_txt,
                            size=17, fill=tok["accent_text"] if is_hl else tok["ink"],
                            weight=700 if is_hl else 500, anchor="start",
                        )
                    )
                else:
                    parts.append(_svg_harvey_ball(cell_x0 + col_w / 2.0, ymid, ball_r, sc, fill_hex=fill_c, ring_hex=ring_c, bg_hex=bg_c))

        # 底部五档哈维球图例
        if plan["show_legend"]:
            leg_items = [(0, "缺失"), (25, "薄弱"), (50, "达标"), (75, "较强"), (100, "领先")]
            ly = plan["leg_y"] + plan["leg_h"] / 2.0
            step_l = min(136.0, (w - 40.0) / len(leg_items))
            start_lx = x + w - step_l * len(leg_items)
            for idx_l, (lscore, ltxt) in enumerate(leg_items):
                lx = start_lx + idx_l * step_l + 14.0
                parts.append(_svg_harvey_ball(lx, ly, 9.5, lscore, fill_hex=tok["ink"], ring_hex=tok["muted"], bg_hex=tok["surface"], stroke_w=1.6))
                parts.append(_svg_text(lx + 16.0, ly + 5.5, ltxt, size=16, fill=tok["muted"], weight=500))

    return parts


# ---------------------------------------------------------------------------
# 2. 原生可编辑 PPTX 形状构建器（100% 原生 OOXML，零光栅化）
# ---------------------------------------------------------------------------

def add_v49_native_diagram(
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
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
    from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
    from pptx.oxml import parse_xml
    from pptx.oxml.ns import nsdecls
    from pptx.util import Emu, Pt

    add_card = helpers["add_card"]
    write_lines = helpers["write_lines"]
    clear_shadow = helpers["clear_shadow"]
    created: list[Any] = []

    def _add_rect(rx: float, ry: float, rw: float, rh: float, fill_hex: str, name: str, border_hex: str | None = None, border_pt: float = 0.0) -> Any:
        shp = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE,
            Emu(round(rx * px)),
            Emu(round(ry * py)),
            Emu(max(12700, round(rw * px))),
            Emu(max(12700, round(rh * py))),
        )
        shp.name = name
        shp.fill.solid()
        shp.fill.fore_color.rgb = RGBColor.from_string(_norm_hex(fill_hex))
        if border_hex and border_pt > 0.0:
            shp.line.color.rgb = RGBColor.from_string(_norm_hex(border_hex))
            shp.line.width = Pt(border_pt)
        else:
            shp.line.fill.background()
        clear_shadow(shp)
        return shp

    def _add_tb(
        tx: float,
        ty: float,
        tw: float,
        th: float,
        lines: list[tuple[str, float, str, bool]],
        name: str,
        align: Any = PP_ALIGN.LEFT,
        margin_pt: float = 4.0,
        anchor: Any = MSO_ANCHOR.MIDDLE,
        word_wrap: bool = True,
    ) -> Any:
        tb = slide.shapes.add_textbox(
            Emu(round(tx * px)),
            Emu(round(ty * py)),
            Emu(max(12700, round(tw * px))),
            Emu(max(12700, round(th * py))),
        )
        tb.name = name
        write_lines(tb, lines, font_name=font_name, align=align, anchor=anchor, margin_pt=margin_pt)
        tb.text_frame.word_wrap = word_wrap
        return tb

    def _add_line(x1: float, y1: float, x2: float, y2: float, color_hex: str, width_pt: float, name: str, dashed: bool = False) -> Any:
        conn = slide.shapes.add_connector(
            MSO_CONNECTOR.STRAIGHT,
            Emu(round(x1 * px)),
            Emu(round(y1 * py)),
            Emu(round(x2 * px)),
            Emu(round(y2 * py)),
        )
        conn.name = name
        conn.line.color.rgb = RGBColor.from_string(_norm_hex(color_hex))
        conn.line.width = Pt(width_pt)
        if dashed:
            ln = conn.line._get_or_add_ln()
            ln.append(parse_xml(f'<a:prstDash {nsdecls("a")} val="sysDash"/>'))
        clear_shadow(conn)
        return conn

    def _add_native_harvey(cx: float, cy: float, r: float, score: int, fill_hex: str, ring_hex: str, bg_hex: str, name_base: str) -> None:
        s = _normalize_harvey_score(score)
        d = r * 2.0
        ring = slide.shapes.add_shape(
            MSO_SHAPE.OVAL,
            Emu(round((cx - r) * px)),
            Emu(round((cy - r) * py)),
            Emu(max(12700, round(d * px))),
            Emu(max(12700, round(d * py))),
        )
        ring.name = f"{name_base}-ring"
        ring.fill.solid()
        ring.fill.fore_color.rgb = RGBColor.from_string(_norm_hex(fill_hex if s >= 100 else bg_hex))
        ring.line.color.rgb = RGBColor.from_string(_norm_hex(ring_hex))
        ring.line.width = Pt(1.5)
        clear_shadow(ring)
        created.append(ring)

        if 0 < s < 100:
            sector = _add_custgeom_shape(
                slide,
                left_emu=round((cx - r) * px),
                top_emu=round((cy - r) * py),
                width_emu=max(12700, round(d * px)),
                height_emu=max(12700, round(d * py)),
                path_xml=_custgeom_sector_path_xml(s),
                fill_hex=fill_hex,
                line_hex=None,
                line_pt=0.0,
                name=f"{name_base}-sector",
                clear_shadow=clear_shadow,
            )
            created.append(sector)

    if kind == "strategy_house":
        plan = _plan_strategy_house(spec, x, top_y, w, area_h)
        rf = plan["roof"]
        roof_path = (
            '<a:moveTo><a:pt x="0" y="100000"/></a:moveTo>'
            '<a:lnTo><a:pt x="0" y="34000"/></a:lnTo>'
            '<a:lnTo><a:pt x="50000" y="0"/></a:lnTo>'
            '<a:lnTo><a:pt x="100000" y="34000"/></a:lnTo>'
            '<a:lnTo><a:pt x="100000" y="100000"/></a:lnTo>'
            "<a:close/>"
        )
        created.append(
            _add_custgeom_shape(
                slide,
                left_emu=round(rf["x"] * px),
                top_emu=round(rf["y"] * py),
                width_emu=round(rf["w"] * px),
                height_emu=round(rf["h"] * py),
                path_xml=roof_path,
                fill_hex=tok["accent"],
                line_hex=None,
                name=f"{prefix}roof",
                clear_shadow=clear_shadow,
            )
        )
        roof_lines: list[tuple[str, float, str, bool]] = [(rf["title"], 17.5, tok["on_accent"], True)]
        if rf["subtitle"]:
            roof_lines.append((rf["subtitle"], 14.0, tok["on_accent"], False))
        created.append(
            _add_tb(
                rf["x"] + 28.0,
                rf["y"] + rf["h"] * 0.34,
                rf["w"] - 56.0,
                rf["h"] * 0.62,
                roof_lines,
                f"{prefix}roof-txt",
                align=PP_ALIGN.CENTER,
                margin_pt=2.0,
                anchor=MSO_ANCHOR.MIDDLE,
            )
        )

        for pil in plan["pillars"]:
            active = hl is not None and pil["index"] == hl
            px0, py0, pw, ph = pil["x"], pil["y"], pil["w"], pil["h"]
            card = add_card(
                slide, px0, py0, pw, ph, px, py,
                fill_hex=tok["accent_tint"] if active else tok["surface"],
                border_hex=tok["accent"] if active else tok["hairline"],
                border_pt=2.0 if active else 1.2,
                name=f"{prefix}pillar-{pil['index']}",
            )
            created.append(card)
            created.append(_add_rect(px0 + 1.0, py0 + 1.0, pw - 2.0, 7.0, tok["accent"] if active else tok["ink"], f"{prefix}crown-{pil['index']}"))
            created.append(
                _add_tb(
                    px0 + 10.0, py0 + 18.0, pw - 20.0, 32.0,
                    [(pil["tag"], 14.0, tok["accent_text"], True)],
                    f"{prefix}ptag-{pil['index']}",
                    margin_pt=2.0, anchor=MSO_ANCHOR.MIDDLE, word_wrap=False,
                )
            )
            created.append(
                _add_tb(
                    px0 + 10.0, py0 + 52.0, pw - 20.0, 44.0,
                    [(pil["title"], 16.0, tok["ink"], True)],
                    f"{prefix}phdr-{pil['index']}",
                    margin_pt=2.0, anchor=MSO_ANCHOR.MIDDLE,
                )
            )
            created.append(_add_line(px0 + 14.0, py0 + 106.0, px0 + pw - 14.0, py0 + 106.0, tok["hairline"], 0.8, f"{prefix}pdiv-{pil['index']}"))
            body_lines: list[tuple[str, float, str, bool]] = [
                (f"• {pt_txt}", 14.0, tok["ink"], False) for pt_txt in pil["points"]
            ]
            if body_lines:
                tb_body = slide.shapes.add_textbox(
                    Emu(round((px0 + 6.0) * px)),
                    Emu(round((py0 + 114.0) * py)),
                    Emu(max(12700, round((pw - 12.0) * px))),
                    Emu(max(12700, round((ph - 122.0) * py))),
                )
                tb_body.name = f"{prefix}pbody-{pil['index']}"
                write_lines(tb_body, body_lines, font_name=font_name, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, margin_pt=2.0)
                created.append(tb_body)

        for idx, fb in enumerate(plan["foundations"]):
            fx0, fy0, fw, fh = fb["x"], fb["y"], fb["w"], fb["h"]
            created.append(
                add_card(
                    slide, fx0, fy0, fw, fh, px, py,
                    fill_hex=tok["surface_alt"],
                    border_hex=tok["hairline"],
                    border_pt=1.0,
                    name=f"{prefix}found-{idx}",
                )
            )
            created.append(_add_rect(fx0, fy0, 7.0, fh, tok["accent"], f"{prefix}fbar-{idx}"))
            f_lines: list[tuple[str, float, str, bool]] = [(fb["title"], 15.0, tok["ink"], True)]
            if fb["body"]:
                f_lines.append((fb["body"], 14.0, tok["muted"], False))
            created.append(
                _add_tb(
                    fx0 + 16.0, fy0 + 4.0, fw - 24.0, fh - 8.0,
                    f_lines, f"{prefix}ftxt-{idx}",
                    align=PP_ALIGN.LEFT if fb["body"] else PP_ALIGN.CENTER,
                    margin_pt=4.0,
                )
            )

    elif kind == "quadrant":
        plan = _plan_quadrant(spec, x, top_y, w, area_h, hl)
        px0, py0, pw, ph, mx, my = plan["px0"], plan["py0"], plan["pw"], plan["ph"], plan["mx"], plan["my"]
        hlq = plan["highlight_quadrant"]
        quad_boxes = [
            ("top_left", px0, py0, pw / 2.0, ph / 2.0, PP_ALIGN.LEFT, py0 + 10.0),
            ("top_right", mx, py0, pw / 2.0, ph / 2.0, PP_ALIGN.RIGHT, py0 + 10.0),
            ("bottom_left", px0, my, pw / 2.0, ph / 2.0, PP_ALIGN.LEFT, py0 + ph - 48.0),
            ("bottom_right", mx, my, pw / 2.0, ph / 2.0, PP_ALIGN.RIGHT, py0 + ph - 48.0),
        ]
        for qk, qx, qy, qw, qh, qalign, qly in quad_boxes:
            is_qhl = qk == hlq
            created.append(
                _add_rect(
                    qx, qy, qw, qh,
                    tok["accent_tint"] if is_qhl else tok["surface"],
                    f"{prefix}q-{qk}",
                    border_hex=tok["hairline"],
                    border_pt=0.8,
                )
            )
            created.append(
                _add_tb(
                    qx + 14.0, qly, qw - 28.0, 34.0,
                    [(plan["quadrants"][qk], 14.0, tok["accent_text"] if is_qhl else tok["muted"], True)],
                    f"{prefix}qlbl-{qk}", align=qalign, margin_pt=2.0,
                )
            )

        created.append(_add_line(px0, my, px0 + pw, my, tok["muted"], 1.2, f"{prefix}haxis", dashed=True))
        created.append(_add_line(mx, py0, mx, py0 + ph, tok["muted"], 1.2, f"{prefix}vaxis", dashed=True))
        created.append(_add_line(px0, py0 + ph, px0 + pw, py0 + ph, tok["ink"], 1.6, f"{prefix}xborder"))
        created.append(_add_line(px0, py0, px0, py0 + ph, tok["ink"], 1.6, f"{prefix}yborder"))
        created.append(
            _add_tb(
                px0, py0 + ph + 10.0, pw, 36.0,
                [(plan["x_label"], 14.0, tok["ink"], True)],
                f"{prefix}xlabel", align=PP_ALIGN.CENTER, margin_pt=2.0, word_wrap=False,
            )
        )
        # 左侧 Y 轴名（单行全宽置于图框顶边之上，绝不折行遮挡象限）
        created.append(
            _add_tb(
                px0, top_y, pw, 36.0,
                [(plan["y_label"], 14.0, tok["ink"], True)],
                f"{prefix}ylabel", align=PP_ALIGN.LEFT, margin_pt=1.0, word_wrap=False,
            )
        )

        for nd in plan["nodes"]:
            cx, cy, rad = nd["cx"], nd["cy"], nd["r"]
            if nd["highlight"]:
                halo = slide.shapes.add_shape(
                    MSO_SHAPE.OVAL,
                    Emu(round((cx - rad - 6.0) * px)),
                    Emu(round((cy - rad - 6.0) * py)),
                    Emu(max(12700, round((rad + 6.0) * 2.0 * px))),
                    Emu(max(12700, round((rad + 6.0) * 2.0 * py))),
                )
                halo.name = f"{prefix}halo-{nd['index']}"
                halo.fill.background()
                halo.line.color.rgb = RGBColor.from_string(_norm_hex(tok["accent"]))
                halo.line.width = Pt(1.4)
                clear_shadow(halo)
                created.append(halo)

            dot = slide.shapes.add_shape(
                MSO_SHAPE.OVAL,
                Emu(round((cx - rad) * px)),
                Emu(round((cy - rad) * py)),
                Emu(max(12700, round(rad * 2.0 * px))),
                Emu(max(12700, round(rad * 2.0 * py))),
            )
            dot.name = f"{prefix}dot-{nd['index']}"
            dot.fill.solid()
            dot.fill.fore_color.rgb = RGBColor.from_string(_norm_hex(tok["accent"] if nd["highlight"] else tok["ink"]))
            dot.line.color.rgb = RGBColor.from_string(_norm_hex(tok["surface"]))
            dot.line.width = Pt(1.8)
            clear_shadow(dot)
            created.append(dot)

            lbl = f'{nd["title"]} · {nd["tag"]}' if nd["tag"] else nd["title"]
            est_w = sum(29.0 if ord(ch) >= 128 else 16.5 for ch in lbl) + 26.0
            lw = min(pw * 0.46, max(136.0, est_w))
            place_left = nd["place_left"]
            if (not place_left) and nd["xv"] < 50.0 and (cx + rad + 10.0 + lw > mx - 6.0) and (cx - rad - 10.0 - lw >= px0 + 6.0):
                place_left = True
            lx = (cx - rad - 10.0 - lw) if place_left else (cx + rad + 10.0)
            lx = max(px0 + 6.0, min(px0 + pw - lw - 6.0, lx))
            created.append(
                _add_tb(
                    lx, nd["label_y"] - 18.0, lw, 36.0,
                    [(lbl, 14.5 if nd["highlight"] else 14.0, tok["accent_text"] if nd["highlight"] else tok["ink"], True)],
                    f"{prefix}lbl-{nd['index']}",
                    align=PP_ALIGN.RIGHT if place_left else PP_ALIGN.LEFT,
                    margin_pt=2.0,
                    word_wrap=False,
                )
            )

    elif kind == "harvey_matrix":
        plan = _plan_harvey_matrix(spec, x, top_y, w, area_h)
        dim_w, col_w = plan["dim_w"], plan["col_w"]
        hdr_h, body_h = plan["hdr_h"], plan["body_h"]
        hl_col = plan["hl_col"]
        total_tbl_h = hdr_h + body_h

        created.append(
            add_card(
                slide, x, top_y, w, total_tbl_h, px, py,
                fill_hex=tok["surface"], border_hex=tok["hairline"], border_pt=1.0,
                name=f"{prefix}frame",
            )
        )
        created.append(_add_rect(x, top_y, w, hdr_h, tok["surface_alt"], f"{prefix}hdr-bg"))
        created.append(
            _add_tb(
                x + 14.0, top_y + 4.0, dim_w - 20.0, hdr_h - 8.0,
                [(_clean(spec.get("dimension_header") or "核心评估维度"), 15.0, tok["ink"], True)],
                f"{prefix}dim-hdr", align=PP_ALIGN.LEFT, margin_pt=4.0,
            )
        )

        for r_idx, row in enumerate(plan["rows"]):
            ry, rh = row["y"], row["h"]
            if r_idx % 2 == 1:
                created.append(_add_rect(x + 1.0, ry, w - 2.0, rh, tok["surface_alt"], f"{prefix}zebra-{r_idx}"))
            created.append(_add_line(x, ry, x + w, ry, tok["hairline"], 0.8, f"{prefix}hrule-{r_idx}"))

        if hl_col is not None:
            hx = x + dim_w + hl_col * col_w
            created.append(
                add_card(
                    slide, hx, top_y, col_w, total_tbl_h, px, py,
                    fill_hex=tok["accent_tint"], border_hex=tok["accent"], border_pt=2.0,
                    name=f"{prefix}hl-col",
                )
            )
            created.append(_add_rect(hx, top_y, col_w, hdr_h, tok["accent"], f"{prefix}hl-hdr"))

        for c_idx, col in enumerate(plan["cols"]):
            cx0 = x + dim_w + c_idx * col_w
            is_hl = hl_col is not None and c_idx == hl_col
            txt_c = tok["on_accent"] if is_hl else tok["ink"]
            c_lines: list[tuple[str, float, str, bool]] = [(col["title"], 15.5, txt_c, True)]
            if col["subtitle"]:
                c_lines.append((col["subtitle"], 14.0, txt_c if is_hl else tok["muted"], False))
            created.append(_add_tb(cx0 + 6.0, top_y + 4.0, col_w - 12.0, hdr_h - 8.0, c_lines, f"{prefix}chdr-{c_idx}", align=PP_ALIGN.CENTER, margin_pt=2.0))

        ball_r = max(12.0, min(17.0, (plan["rows"][0]["h"] if plan["rows"] else 64.0) * 0.24))
        for row in plan["rows"]:
            ry, rh = row["y"], row["h"]
            ymid = ry + rh / 2.0
            r_lines: list[tuple[str, float, str, bool]] = [(row["title"], 15.0, tok["ink"], True)]
            if row["note"]:
                r_lines.append((row["note"], 14.0, tok["muted"], False))
            created.append(_add_tb(x + 14.0, ry + 4.0, dim_w - 20.0, rh - 8.0, r_lines, f"{prefix}row-{row['index']}", align=PP_ALIGN.LEFT, margin_pt=3.0))

            for c_idx, sc in enumerate(row["scores"]):
                is_hl = hl_col is not None and c_idx == hl_col
                cell_x0 = x + dim_w + c_idx * col_w
                val_txt = row["values"][c_idx]
                fill_c = tok["accent"] if is_hl else tok["ink"]
                ring_c = tok["accent"] if is_hl else tok["muted"]
                bg_c = tok["accent_tint"] if is_hl else tok["surface"]
                if val_txt:
                    bx = cell_x0 + max(28.0, col_w * 0.24)
                    _add_native_harvey(bx, ymid, ball_r, sc, fill_c, ring_c, bg_c, f"{prefix}hb-{row['index']}-{c_idx}")
                    created.append(
                        _add_tb(
                            bx + ball_r + 12.0, ry + 10.0, max(64.0, cell_x0 + col_w - (bx + ball_r + 18.0)), max(34.0, rh - 20.0),
                            [(val_txt, 14.0, tok["accent_text"] if is_hl else tok["ink"], is_hl)],
                            f"{prefix}hv-{row['index']}-{c_idx}", align=PP_ALIGN.LEFT, margin_pt=2.0, anchor=MSO_ANCHOR.MIDDLE, word_wrap=False,
                        )
                    )
                else:
                    _add_native_harvey(cell_x0 + col_w / 2.0, ymid, ball_r, sc, fill_c, ring_c, bg_c, f"{prefix}hb-{row['index']}-{c_idx}")

        if plan["show_legend"]:
            leg_items = [(0, "缺失"), (25, "薄弱"), (50, "达标"), (75, "较强"), (100, "领先")]
            ly = plan["leg_y"] + plan["leg_h"] / 2.0
            step_l = min(136.0, (w - 40.0) / len(leg_items))
            start_lx = x + w - step_l * len(leg_items)
            for idx_l, (lscore, ltxt) in enumerate(leg_items):
                lx = start_lx + idx_l * step_l + 14.0
                _add_native_harvey(lx, ly, 9.0, lscore, tok["ink"], tok["muted"], tok["surface"], f"{prefix}leg-{idx_l}")
                created.append(
                    _add_tb(
                        lx + 14.0, plan["leg_y"], max(60.0, step_l - 22.0), plan["leg_h"],
                        [(ltxt, 14.0, tok["muted"], False)],
                        f"{prefix}ltxt-{idx_l}", align=PP_ALIGN.LEFT, margin_pt=2.0, anchor=MSO_ANCHOR.MIDDLE, word_wrap=False,
                    )
                )

    return created
