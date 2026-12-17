"""原生可编辑结构图解引擎（flow / layers / matrix / timeline）。

网页预览侧仅依赖 Python 标准库（兼容 python -S），PPTX 侧延迟导入 python-pptx，
直接生成可改字、可换色、支持可选 Morph 命名的原生 OOXML 形状与连接线。
"""
from __future__ import annotations

from html import escape
from html.parser import HTMLParser
import math
import re
from typing import Any

from _diagram_layouts_v3 import (
    EXTRA_DIAGRAM_KINDS,
    add_extra_native_diagram,
    check_diagram_overflow,
    render_extra_diagram_svg,
)

DIAGRAM_KINDS = ("flow", "layers", "matrix", "timeline") + EXTRA_DIAGRAM_KINDS

_DEFAULT_LIGHT_TOKENS = {
    "surface": "FFFFFF",
    "surface_alt": "F4F1EA",
    "ink": "181615",
    "muted": "57534E",
    "accent": "B84A27",
    "accent_text": "9A3412",
    "accent_tint": "FAEDE6",
    "hairline": "D6D1C7",
    "on_accent": "FFFFFF",
}
_DEFAULT_DARK_TOKENS = {
    "surface": "1F1D1B",
    "surface_alt": "292623",
    "ink": "F4EFE6",
    "muted": "C4BEB4",
    "accent": "E07A52",
    "accent_text": "F09A74",
    "accent_tint": "33251F",
    "hairline": "423D38",
    "on_accent": "151311",
}


def _hex(raw: str | None, fallback: str) -> str:
    val = str(raw or "").strip().lstrip("#")
    return val.upper() if re.fullmatch(r"[0-9a-fA-F]{6}", val) else fallback


def _blend_hex(fg: str, bg: str, ratio: float) -> str:
    r = max(0.0, min(1.0, float(ratio)))
    a = bytes.fromhex(_hex(fg, "B84A27"))
    b = bytes.fromhex(_hex(bg, "FFFFFF"))
    return "".join(f"{round(x * r + y * (1.0 - r)):02X}" for x, y in zip(a, b))


def _resolve_tokens(palette: dict[str, Any] | None, spec: dict[str, Any]) -> dict[str, str]:
    pol = str((palette or {}).get("polarity") or spec.get("polarity") or "light").strip().lower()
    base = dict(_DEFAULT_DARK_TOKENS if pol == "dark" else _DEFAULT_LIGHT_TOKENS)
    if isinstance(palette, dict):
        surf = palette.get("surfaces") or {}
        sem = palette.get("semantic") or {}
        base["surface"] = _hex(surf.get("surface_2") or surf.get("surface_1"), base["surface"])
        base["surface_alt"] = _hex(surf.get("surface_3") or surf.get("surface_1"), base["surface_alt"])
        base["ink"] = _hex(sem.get("text_primary"), base["ink"])
        base["muted"] = _hex(sem.get("text_secondary"), base["muted"])
        base["accent"] = _hex(sem.get("accent_fill") or palette.get("accent"), base["accent"])
        base["accent_text"] = _hex(sem.get("accent_text") or base["accent"], base["accent_text"])
        base["hairline"] = _hex(sem.get("hairline"), base["hairline"])
        base["accent_tint"] = _blend_hex(base["accent"], base["surface"], 0.14 if pol == "dark" else 0.11)
        base["on_accent"] = _hex(sem.get("on_accent"), base["on_accent"])
    for key in ("accent", "ink", "surface", "hairline"):
        if spec.get(key):
            base[key] = _hex(spec[key], base[key])
    if spec.get("accent"):
        base["accent_text"] = base["accent"]
        base["accent_tint"] = _blend_hex(base["accent"], base["surface"], 0.14 if pol == "dark" else 0.11)
    return base


def validate_diagram_spec(spec: dict[str, Any]) -> dict[str, Any]:
    """校验单张结构图解规格并返回规范化字段。"""
    if not isinstance(spec, dict):
        raise ValueError("diagram 条目必须为字典。")
    diag_id = str(spec.get("id") or "").strip()
    if not diag_id:
        raise ValueError("diagram 缺少 id。")
    kind = str(spec.get("kind") or "").strip().lower()
    if kind not in DIAGRAM_KINDS:
        raise ValueError(f"图解 {diag_id} 类型不支持：{kind}（可用：{', '.join(DIAGRAM_KINDS)}）")
    items = spec.get("items")
    if not isinstance(items, list) or not items:
        raise ValueError(f"图解 {diag_id} 缺少 items 列表。")
    if kind == "matrix" and len(items) != 4:
        raise ValueError(f"矩阵图解 {diag_id} 需要恰好 4 个象限条目（当前 {len(items)} 个）。")
    if kind == "layers" and not (2 <= len(items) <= 5):
        raise ValueError(f"分层架构图解 {diag_id} 需包含 2–5 层（当前 {len(items)} 层）。")
    if kind in ("flow", "timeline") and not (2 <= len(items) <= 6):
        raise ValueError(f"图解 {diag_id} 需包含 2–6 个节点（当前 {len(items)} 个）。")
    if kind == "architecture" and not (2 <= len(items) <= 5):
        raise ValueError(f"架构总图 {diag_id} 需包含 2–5 层（当前 {len(items)} 层）。")
    if kind == "funnel" and not (2 <= len(items) <= 6):
        raise ValueError(f"漏斗图解 {diag_id} 需包含 2–6 级（当前 {len(items)} 级）。")
    if kind == "cycle" and not (3 <= len(items) <= 6):
        raise ValueError(f"飞轮闭环图解 {diag_id} 需包含 3–6 个环节（当前 {len(items)} 个）。")
    if kind == "tree":
        min_tree = 2 if isinstance(spec.get("root"), dict) else 3
        if not (min_tree <= len(items) <= 6):
            raise ValueError(f"树状图解 {diag_id} 需包含 {min_tree}–6 个节点（当前 {len(items)} 个）。")
    if kind == "hub_spoke":
        min_hs = 3 if isinstance(spec.get("center"), dict) else 4
        if not (min_hs <= len(items) <= 7):
            raise ValueError(f"核心辐射图解 {diag_id} 需包含 {min_hs}–7 个节点（当前 {len(items)} 个）。")
    if kind == "swimlane" and not (2 <= len(items) <= 4):
        raise ValueError(f"泳道图解 {diag_id} 需包含 2–4 条角色泳道（当前 {len(items)} 条）。")
    box = spec.get("box")
    if box is not None:
        if not isinstance(box, (list, tuple)) or len(box) != 4 or not all(
            type(v) in (int, float) and math.isfinite(v) for v in box
        ):
            raise ValueError(f"图解 {diag_id} 的 box 应为四个有限数字。")
        if box[2] < 160 or box[3] < 120:
            raise ValueError(f"图解 {diag_id} 区域过小：{box}")
    hl = spec.get("highlight")
    if hl is not None and (type(hl) is not int or not (0 <= hl < len(items))):
        raise ValueError(f"图解 {diag_id} 的 highlight 索引越界：{hl}")
    return spec


def _highlight_index(spec: dict[str, Any]) -> int | None:
    hl = spec.get("highlight")
    return hl if type(hl) is int else None


# ---------------------------------------------------------------------------
# 1. 纯标准库离线网页 SVG 预览生成器（保证 deck.html 与 PPTX 双端同步）
# ---------------------------------------------------------------------------

def _svg_text(x: float, y: float, text: str, *, size: float, fill: str, weight: int = 400,
              anchor: str = "start", font: str = "Noto Sans SC, Microsoft YaHei, sans-serif") -> str:
    return (
        f'<text x="{x:.1f}" y="{y:.1f}" font-family="{escape(font)}" font-size="{size:.1f}" '
        f'font-weight="{weight}" fill="#{fill}" text-anchor="{anchor}">{escape(text)}</text>'
    )


def _wrap_chars(text: str, max_units: float) -> list[str]:
    """轻量按视觉宽度断行（中文记 1.0，ASCII 记 0.55），供网页 SVG 多行预览使用。"""
    lines: list[str] = []
    for raw in str(text or "").splitlines():
        cur: list[str] = []
        width = 0.0
        for ch in raw:
            u = 0.55 if ord(ch) < 128 else 1.0
            if cur and width + u > max_units:
                lines.append("".join(cur))
                cur = [ch]
                width = u
            else:
                cur.append(ch)
                width += u
        if cur:
            lines.append("".join(cur))
    return lines[:4]


def render_diagram_svg(spec: dict[str, Any], *, palette: dict[str, Any] | None = None) -> str:
    """将结构图解渲染为自适应 viewBox 的离线 SVG 字符串（零第三方依赖）。"""
    validate_diagram_spec(spec)
    tok = _resolve_tokens(palette, spec)
    kind = str(spec["kind"]).strip().lower()
    items = spec["items"]
    hl = _highlight_index(spec)
    box = spec.get("box")
    w = float(box[2]) if box else 1080.0
    h = float(box[3]) if box else 520.0
    title = str(spec.get("title") or "").strip()
    parts: list[str] = []

    top_y = 12.0
    if title:
        parts.append(_svg_text(12.0, 34.0, title, size=24, fill=tok["ink"], weight=700))
        top_y = 54.0
    area_h = max(120.0, h - top_y - 10.0)

    if kind == "flow":
        vertical = str(spec.get("direction") or "horizontal").strip().lower() == "vertical"
        n = len(items)
        gap = 34.0 if not vertical else 24.0
        if not vertical:
            card_w = (w - 24.0 - gap * (n - 1)) / n
            card_h = min(area_h - 16.0, 340.0)
            cy = top_y + (area_h - card_h) / 2.0
            for i, it in enumerate(items):
                cx = 12.0 + i * (card_w + gap)
                active = i == hl
                fill = tok["accent_tint"] if active else tok["surface"]
                stroke = tok["accent"] if active else tok["hairline"]
                sw = 2.4 if active else 1.4
                parts.append(
                    f'<rect x="{cx:.1f}" y="{cy:.1f}" width="{card_w:.1f}" height="{card_h:.1f}" '
                    f'rx="12" fill="#{fill}" stroke="#{stroke}" stroke-width="{sw}"/>'
                )
                parts.append(
                    f'<rect x="{cx + 16:.1f}" y="{cy:.1f}" width="{max(24.0, card_w - 32):.1f}" '
                    f'height="4" rx="2" fill="#{tok["accent"] if active else tok["hairline"]}"/>'
                )
                tag = str(it.get("tag") or f"{i + 1:02d}")
                parts.append(_svg_text(cx + 18, cy + 36, tag, size=18, fill=tok["accent_text"] if active else tok["muted"], weight=700))
                parts.append(_svg_text(cx + 18, cy + 70, str(it.get("title") or ""), size=24, fill=tok["ink"], weight=700))
                max_u = max(6.0, (card_w - 36.0) / 18.0)
                for li, ln in enumerate(_wrap_chars(str(it.get("body") or ""), max_u)):
                    parts.append(_svg_text(cx + 18, cy + 104 + li * 26, ln, size=18, fill=tok["muted"]))
                if i < n - 1:
                    ax1 = cx + card_w + 5
                    ax2 = cx + card_w + gap - 7
                    ay = cy + card_h / 2.0
                    parts.append(f'<line x1="{ax1:.1f}" y1="{ay:.1f}" x2="{ax2:.1f}" y2="{ay:.1f}" stroke="#{tok["accent"]}" stroke-width="2.5"/>')
                    parts.append(f'<polygon points="{ax2 + 5:.1f},{ay:.1f} {ax2 - 6:.1f},{ay - 6:.1f} {ax2 - 6:.1f},{ay + 6:.1f}" fill="#{tok["accent"]}"/>')
        else:
            card_h = (area_h - gap * (n - 1)) / n
            card_w = w - 24.0
            for i, it in enumerate(items):
                cy = top_y + i * (card_h + gap)
                active = i == hl
                fill = tok["accent_tint"] if active else tok["surface"]
                stroke = tok["accent"] if active else tok["hairline"]
                parts.append(
                    f'<rect x="12" y="{cy:.1f}" width="{card_w:.1f}" height="{card_h:.1f}" rx="10" '
                    f'fill="#{fill}" stroke="#{stroke}" stroke-width="{2.2 if active else 1.4}"/>'
                )
                tag = str(it.get("tag") or f"{i + 1:02d}")
                parts.append(_svg_text(28, cy + card_h * 0.42, f"{tag}  {it.get('title', '')}", size=22, fill=tok["ink"], weight=700))
                parts.append(_svg_text(28, cy + card_h * 0.76, str(it.get("body") or ""), size=18, fill=tok["muted"]))
                if i < n - 1:
                    ax = 12.0 + card_w / 2.0
                    ay1 = cy + card_h + 4
                    ay2 = cy + card_h + gap - 6
                    parts.append(f'<line x1="{ax:.1f}" y1="{ay1:.1f}" x2="{ax:.1f}" y2="{ay2:.1f}" stroke="#{tok["accent"]}" stroke-width="2.2"/>')
                    parts.append(f'<polygon points="{ax:.1f},{ay2 + 5:.1f} {ax - 6:.1f},{ay2 - 5:.1f} {ax + 6:.1f},{ay2 - 5:.1f}" fill="#{tok["accent"]}"/>')

    elif kind == "layers":
        n = len(items)
        gap = 16.0
        row_h = (area_h - gap * (n - 1)) / n
        label_w = max(160.0, w * 0.22)
        mod_area_x = 12.0 + label_w + 16.0
        mod_area_w = max(200.0, w - mod_area_x - 12.0)
        for i, layer in enumerate(items):
            ry = top_y + i * (row_h + gap)
            active = i == hl
            l_fill = tok["accent"] if active else tok["surface_alt"]
            l_ink = tok["on_accent"] if active else tok["ink"]
            parts.append(
                f'<rect x="12" y="{ry:.1f}" width="{label_w:.1f}" height="{row_h:.1f}" rx="10" '
                f'fill="#{l_fill}" stroke="#{tok["accent"] if active else tok["hairline"]}" stroke-width="1.4"/>'
            )
            parts.append(_svg_text(12 + label_w / 2.0, ry + row_h / 2.0 + 7, str(layer.get("label") or layer.get("title") or ""), size=21, fill=l_ink, weight=700, anchor="middle"))
            mods = [str(m) for m in (layer.get("modules") or [layer.get("body") or ""]) if str(m).strip()] or [""]
            m_gap = 12.0
            mw = (mod_area_w - m_gap * (len(mods) - 1)) / len(mods)
            for j, m_txt in enumerate(mods):
                mx = mod_area_x + j * (mw + m_gap)
                m_fill = tok["accent_tint"] if active else tok["surface"]
                m_stroke = tok["accent"] if active else tok["hairline"]
                parts.append(
                    f'<rect x="{mx:.1f}" y="{ry:.1f}" width="{mw:.1f}" height="{row_h:.1f}" rx="8" '
                    f'fill="#{m_fill}" stroke="#{m_stroke}" stroke-width="{2.0 if active else 1.2}"/>'
                )
                parts.append(_svg_text(mx + mw / 2.0, ry + row_h / 2.0 + 6, m_txt, size=19, fill=tok["ink"], weight=600, anchor="middle"))

    elif kind == "matrix":
        x_label = str(spec.get("x_label") or "").strip()
        y_label = str(spec.get("y_label") or "").strip()
        left_pad = 44.0 if y_label else 12.0
        bot_pad = 36.0 if x_label else 12.0
        mw = max(200.0, w - left_pad - 12.0)
        mh = max(140.0, area_h - bot_pad)
        gap = 18.0
        cw = (mw - gap) / 2.0
        ch = (mh - gap) / 2.0
        mid_x = left_pad + cw + gap / 2.0
        mid_y = top_y + ch + gap / 2.0
        parts.append(f'<line x1="{mid_x:.1f}" y1="{top_y:.1f}" x2="{mid_x:.1f}" y2="{top_y + mh:.1f}" stroke="#{tok["hairline"]}" stroke-width="1.6"/>')
        parts.append(f'<line x1="{left_pad:.1f}" y1="{mid_y:.1f}" x2="{left_pad + mw:.1f}" y2="{mid_y:.1f}" stroke="#{tok["hairline"]}" stroke-width="1.6"/>')
        if x_label:
            parts.append(_svg_text(left_pad + mw / 2.0, top_y + mh + 26, x_label, size=18, fill=tok["muted"], weight=600, anchor="middle"))
        if y_label:
            parts.append(
                f'<text x="22" y="{top_y + mh / 2.0:.1f}" font-family="Noto Sans SC, Microsoft YaHei, sans-serif" '
                f'font-size="18" font-weight="600" fill="#{tok["muted"]}" text-anchor="middle" '
                f'transform="rotate(-90 22 {top_y + mh / 2.0:.1f})">{escape(y_label)}</text>'
            )
        for idx, it in enumerate(items):
            r_idx, c_idx = divmod(idx, 2)
            qx = left_pad + c_idx * (cw + gap)
            qy = top_y + r_idx * (ch + gap)
            active = idx == hl
            parts.append(
                f'<rect x="{qx:.1f}" y="{qy:.1f}" width="{cw:.1f}" height="{ch:.1f}" rx="12" '
                f'fill="#{tok["accent_tint"] if active else tok["surface"]}" '
                f'stroke="#{tok["accent"] if active else tok["hairline"]}" stroke-width="{2.2 if active else 1.3}"/>'
            )
            tag = str(it.get("tag") or "")
            ty = qy + 34
            if tag:
                parts.append(_svg_text(qx + 18, ty, tag, size=16, fill=tok["accent_text"] if active else tok["muted"], weight=700))
                ty += 30
            parts.append(_svg_text(qx + 18, ty, str(it.get("title") or ""), size=22, fill=tok["ink"], weight=700))
            max_u = max(8.0, (cw - 36.0) / 18.0)
            for li, ln in enumerate(_wrap_chars(str(it.get("body") or ""), max_u)):
                parts.append(_svg_text(qx + 18, ty + 30 + li * 24, ln, size=18, fill=tok["muted"]))

    elif kind == "timeline":
        n = len(items)
        axis_y = top_y + max(62.0, area_h * 0.28)
        step = (w - 48.0) / n
        x_start = 24.0 + step * 0.5
        x_end = 24.0 + step * (n - 0.5)
        parts.append(f'<line x1="{x_start:.1f}" y1="{axis_y:.1f}" x2="{x_end:.1f}" y2="{axis_y:.1f}" stroke="#{tok["hairline"]}" stroke-width="3"/>')
        card_top = axis_y + 34.0
        card_h = max(100.0, top_y + area_h - card_top - 6.0)
        for i, it in enumerate(items):
            cx = 24.0 + step * (i + 0.5)
            active = i == hl
            rad = 12.0 if active else 9.0
            parts.append(f'<circle cx="{cx:.1f}" cy="{axis_y:.1f}" r="{rad:.1f}" fill="#{tok["accent"] if active else tok["surface"]}" stroke="#{tok["accent"] if active else tok["ink"]}" stroke-width="3"/>')
            date_txt = str(it.get("date") or it.get("tag") or f"阶段 {i + 1}")
            parts.append(_svg_text(cx, axis_y - 24, date_txt, size=19, fill=tok["accent_text"] if active else tok["muted"], weight=700, anchor="middle"))
            cw = max(110.0, step - 18.0)
            qx = cx - cw / 2.0
            parts.append(
                f'<rect x="{qx:.1f}" y="{card_top:.1f}" width="{cw:.1f}" height="{card_h:.1f}" rx="10" '
                f'fill="#{tok["accent_tint"] if active else tok["surface"]}" '
                f'stroke="#{tok["accent"] if active else tok["hairline"]}" stroke-width="{2.2 if active else 1.2}"/>'
            )
            parts.append(_svg_text(qx + 14, card_top + 34, str(it.get("title") or ""), size=21, fill=tok["ink"], weight=700))
            max_u = max(6.0, (cw - 28.0) / 17.5)
            for li, ln in enumerate(_wrap_chars(str(it.get("body") or ""), max_u)):
                parts.append(_svg_text(qx + 14, card_top + 66 + li * 24, ln, size=17, fill=tok["muted"]))
    elif kind in EXTRA_DIAGRAM_KINDS:
        parts.extend(render_extra_diagram_svg(kind, spec, tok, 24.0, top_y, w - 48.0, area_h, hl))

    label = escape(title or f"{kind} diagram")
    return (
        f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {w:.0f} {h:.0f}" '
        f'style="width:100%;height:100%;display:block;" role="img" aria-label="{label}">'
        + "".join(parts)
        + "</svg>"
    )


class _DiagramSlots(HTMLParser):
    VOID = {"area", "base", "br", "col", "embed", "hr", "img", "input", "link", "meta", "param", "source", "track", "wbr"}

    def __init__(self, source: str):
        super().__init__(convert_charrefs=False)
        self.lines = [0]
        for line in source.splitlines(keepends=True):
            self.lines.append(self.lines[-1] + len(line))
        self.count = 0
        self.stack: list[list[Any]] = []
        self.slots: list[tuple[int, dict[str, str | None], int, int, bool, str]] = []

    def _source_pos(self) -> int:
        line, col = self.getpos()
        return self.lines[line - 1] + col

    def handle_startendtag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        info = dict(attrs)
        if "data-yf-native-diagram" in info:
            pos = self._source_pos()
            raw = self.get_starttag_text() or ""
            self.slots.append((self.count, info, pos, pos + len(raw), True, tag))

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        info = dict(attrs)
        classes = (info.get("class") or "").split()
        is_slide = bool(info.get("data-slide") or "slide" in classes)
        if is_slide:
            self.count += 1
        start = self._source_pos() + len(self.get_starttag_text() or "")
        tracked = "data-yf-native-diagram" in info
        if tag in self.VOID:
            return
        self.stack.append([tag, is_slide, (self.count, info, start, tag) if tracked else None])

    def handle_endtag(self, tag: str) -> None:
        for idx in range(len(self.stack) - 1, -1, -1):
            if self.stack[idx][0] == tag:
                item = self.stack[idx][2]
                del self.stack[idx:]
                if item:
                    self.slots.append((item[0], item[1], item[2], self._source_pos(), False, item[3]))
                return


def prepare_diagrams(
    source: str,
    meta: dict[str, Any],
    *,
    palette: dict[str, Any] | None = None,
    slide_palettes: dict[int, dict[str, Any]] | None = None,
) -> tuple[str, set[str]]:
    """为离线网页中空的 [data-yf-native-diagram] 容器注入矢量 SVG 预览，安全展开自闭合槽位并校验页码归属。"""
    diagrams: dict[str, dict[str, Any]] = {}
    pages: dict[str, int] = {}
    for page, slide in enumerate(meta.get("slides") or [], 1):
        for spec in slide.get("diagrams") or []:
            validate_diagram_spec(spec)
            did = str(spec["id"])
            if did in diagrams:
                raise ValueError(f"图解 id 重复：{did}")
            diagrams[did] = spec
            pages[did] = page
    if not diagrams and "data-yf-native-diagram" not in source.lower():
        return source, set()

    parser = _DiagramSlots(source)
    parser.feed(source)
    parser.close()
    found: set[str] = set()
    changes: list[tuple[int, int, str]] = []
    for page, attrs, left, right, is_self_closing, tag in sorted(parser.slots, key=lambda s: s[2]):
        page = page or (1 if not parser.count and len(meta.get("slides") or []) == 1 else 0)
        did = str(attrs.get("data-yf-native-diagram") or "").strip()
        if did in found or pages.get(did) != page:
            raise ValueError(f"第 {page} 页图解 {did} 重复、错页或未在清单登记。")
        found.add(did)
        page_pal = (slide_palettes or {}).get(page) or palette
        svg = render_diagram_svg(diagrams[did], palette=page_pal)
        if is_self_closing:
            open_tag = re.sub(r"\s*/\s*>$", ">", source[left:right])
            changes.append((left, right, f"{open_tag}{svg}</{tag}>"))
        else:
            body = source[left:right]
            if not re.sub(r"<!--.*?-->", "", body, flags=re.S).strip():
                changes.append((left, right, svg))
    if not changes:
        return source, found
    chunks: list[str] = []
    start = 0
    for a, b, val in changes:
        chunks.extend((source[start:a], val))
        start = b
    chunks.append(source[start:])
    return "".join(chunks), found


# ---------------------------------------------------------------------------
# 2. 原生可编辑 PPTX OOXML 形状与连接线构建器（延迟导入 python-pptx）
# ---------------------------------------------------------------------------

def _apply_font(run: Any, *, size_pt: float, color_hex: str, bold: bool = False, font_name: str = "Noto Sans SC") -> None:
    from pptx.dml.color import RGBColor
    from pptx.oxml.ns import qn
    from pptx.oxml.xmlchemy import OxmlElement
    from pptx.util import Pt

    run.font.size = Pt(max(14.0, float(size_pt)))
    run.font.bold = bold
    run.font.name = font_name
    run.font.color.rgb = RGBColor.from_string(_hex(color_hex, "181615"))
    r_pr = run._r.get_or_add_rPr()
    for tag in ("a:latin", "a:ea", "a:cs"):
        for old in list(r_pr.findall(qn(tag))):
            r_pr.remove(old)
        el = OxmlElement(tag)
        el.set("typeface", font_name)
        r_pr.append(el)


def _clear_shadow(shape: Any) -> None:
    from pptx.oxml.ns import qn
    from pptx.oxml.xmlchemy import OxmlElement

    shape.shadow.inherit = False
    sp_pr = shape._element.spPr
    for old in list(sp_pr.findall(qn("a:effectLst"))):
        sp_pr.remove(old)
    sp_pr.append(OxmlElement("a:effectLst"))


def _add_card(
    slide: Any,
    x: float, y: float, w: float, h: float,
    px: float, py: float,
    *,
    fill_hex: str | None,
    border_hex: str | None,
    border_pt: float = 1.0,
    rounded: bool = True,
    name: str | None = None,
) -> Any:
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.util import Pt

    shape = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE,
        round(x * px), round(y * py), max(1, round(w * px)), max(1, round(h * py)),
    )
    if rounded:
        try:
            shape.adjustments[0] = min(0.14, 12.0 / max(1.0, min(w, h)))
        except Exception:
            pass
    if fill_hex:
        shape.fill.solid()
        shape.fill.fore_color.rgb = RGBColor.from_string(_hex(fill_hex, "FFFFFF"))
    else:
        shape.fill.background()
    if border_hex and border_pt > 0:
        shape.line.color.rgb = RGBColor.from_string(_hex(border_hex, "D6D1C7"))
        shape.line.width = Pt(border_pt)
    else:
        shape.line.fill.background()
    _clear_shadow(shape)
    if name:
        shape.name = name
    return shape


def _add_arrow_connector(
    slide: Any,
    x1: float, y1: float, x2: float, y2: float,
    px: float, py: float,
    *,
    color_hex: str,
    width_pt: float = 1.6,
    arrow: bool = True,
    name: str | None = None,
) -> Any:
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_CONNECTOR
    from pptx.oxml.ns import qn
    from pptx.oxml.xmlchemy import OxmlElement
    from pptx.util import Pt

    conn = slide.shapes.add_connector(
        MSO_CONNECTOR.STRAIGHT,
        round(x1 * px), round(y1 * py), round(x2 * px), round(y2 * py),
    )
    conn.line.color.rgb = RGBColor.from_string(_hex(color_hex, "B84A27"))
    conn.line.width = Pt(width_pt)
    if arrow:
        ln = conn._element.spPr.find(qn("a:ln"))
        if ln is not None:
            tail = OxmlElement("a:tailEnd")
            tail.set("type", "triangle")
            tail.set("w", "med")
            tail.set("len", "med")
            ln.append(tail)
    _clear_shadow(conn)
    if name:
        conn.name = name
    return conn


def _write_card_lines(
    shape: Any,
    lines: list[tuple[str, float, str, bool]],
    *,
    font_name: str,
    align: Any = None,
    anchor: Any = None,
    margin_pt: float = 9.0,
) -> None:
    from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
    from pptx.util import Pt

    tf = shape.text_frame
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = anchor if anchor is not None else MSO_ANCHOR.TOP
    tf.margin_left = tf.margin_right = Pt(margin_pt)
    tf.margin_top = tf.margin_bottom = Pt(margin_pt * 0.85)
    written = 0
    for text, pt_size, color_hex, bold in lines:
        if not str(text or "").strip():
            continue
        p = tf.paragraphs[0] if written == 0 else tf.add_paragraph()
        p.alignment = align if align is not None else PP_ALIGN.LEFT
        if written > 0:
            p.space_before = Pt(4)
        run = p.add_run()
        run.text = str(text).strip()
        _apply_font(run, size_pt=pt_size, color_hex=color_hex, bold=bold, font_name=font_name)
        written += 1


def add_native_diagram(
    slide: Any,
    spec: dict[str, Any],
    px: float,
    py: float,
    *,
    palette: dict[str, Any] | None = None,
) -> list[Any]:
    """在目标幻灯片绘制 100% 原生可编辑结构图解并返回创建的形状列表。"""
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
    from pptx.util import Pt

    validate_diagram_spec(spec)
    if spec.get("box") is None:
        raise ValueError(f"图解 {spec['id']} 缺少 box 坐标（请在清单填写 box 或在网页放置 data-yf-native-diagram 槽位）。")
    x, y, w, h = [float(v) for v in spec["box"]]
    tok = _resolve_tokens(palette, spec)
    kind = str(spec["kind"]).strip().lower()
    items = spec["items"]
    hl = _highlight_index(spec)
    font_name = str(spec.get("font") or "Noto Sans SC")
    did = str(spec["id"])
    prefix = str(spec.get("morph_prefix") or f"diag-{did}-")
    created: list[Any] = []

    top_y = y
    title = str(spec.get("title") or "").strip()
    if title:
        tb = slide.shapes.add_textbox(round(x * px), round(y * py), max(1, round(w * px)), max(1, round(46 * py)))
        tb.name = f"{prefix}title"
        _write_card_lines(tb, [(title, 18.0, tok["ink"], True)], font_name=font_name, margin_pt=2.0)
        created.append(tb)
        top_y = y + 60.0
    area_h = max(100.0, (y + h) - top_y)

    if kind == "flow":
        vertical = str(spec.get("direction") or "horizontal").strip().lower() == "vertical"
        n = len(items)
        gap = 34.0 if not vertical else 24.0
        if not vertical:
            card_w = (w - gap * (n - 1)) / n
            card_h = min(area_h, 360.0)
            cy = top_y + (area_h - card_h) / 2.0
            for i, it in enumerate(items):
                cx = x + i * (card_w + gap)
                active = i == hl
                card = _add_card(
                    slide, cx, cy, card_w, card_h, px, py,
                    fill_hex=tok["accent_tint"] if active else tok["surface"],
                    border_hex=tok["accent"] if active else tok["hairline"],
                    border_pt=2.0 if active else 1.0,
                    name=f"{prefix}{i}",
                )
                tag = str(it.get("tag") or f"{i + 1:02d}")
                _write_card_lines(
                    card,
                    [
                        (tag, 14.0, tok["accent_text"] if active else tok["muted"], True),
                        (str(it.get("title") or ""), 17.0, tok["ink"], True),
                        (str(it.get("body") or ""), 14.0, tok["muted"], False),
                    ],
                    font_name=font_name,
                    margin_pt=10.0,
                )
                created.append(card)
                if i < n - 1:
                    conn = _add_arrow_connector(
                        slide, cx + card_w + 4.0, cy + card_h / 2.0, cx + card_w + gap - 4.0, cy + card_h / 2.0,
                        px, py, color_hex=tok["accent"], name=f"{prefix}edge-{i}",
                    )
                    created.append(conn)
        else:
            card_h = (area_h - gap * (n - 1)) / n
            for i, it in enumerate(items):
                cy = top_y + i * (card_h + gap)
                active = i == hl
                card = _add_card(
                    slide, x, cy, w, card_h, px, py,
                    fill_hex=tok["accent_tint"] if active else tok["surface"],
                    border_hex=tok["accent"] if active else tok["hairline"],
                    border_pt=2.0 if active else 1.0,
                    name=f"{prefix}{i}",
                )
                tag = str(it.get("tag") or f"{i + 1:02d}")
                _write_card_lines(
                    card,
                    [
                        (f"{tag}  {it.get('title', '')}", 16.0, tok["ink"], True),
                        (str(it.get("body") or ""), 14.0, tok["muted"], False),
                    ],
                    font_name=font_name,
                    anchor=MSO_ANCHOR.MIDDLE,
                    margin_pt=10.0,
                )
                created.append(card)
                if i < n - 1:
                    conn = _add_arrow_connector(
                        slide, x + w / 2.0, cy + card_h + 3.0, x + w / 2.0, cy + card_h + gap - 3.0,
                        px, py, color_hex=tok["accent"], name=f"{prefix}edge-{i}",
                    )
                    created.append(conn)

    elif kind == "layers":
        n = len(items)
        gap = 16.0
        row_h = (area_h - gap * (n - 1)) / n
        label_w = max(190.0, w * 0.28)
        mod_x0 = x + label_w + 16.0
        mod_w_total = max(160.0, w - label_w - 16.0)
        for i, layer in enumerate(items):
            ry = top_y + i * (row_h + gap)
            active = i == hl
            rail = _add_card(
                slide, x, ry, label_w, row_h, px, py,
                fill_hex=tok["accent"] if active else tok["surface_alt"],
                border_hex=tok["accent"] if active else tok["hairline"],
                border_pt=1.2,
                name=f"{prefix}layer-{i}",
            )
            tag_txt = str(layer.get("tag") or "").strip()
            lbl_txt = str(layer.get("label") or layer.get("title") or "").strip()
            rail_lines = []
            if tag_txt:
                rail_lines.append((tag_txt, 14.0, tok["on_accent"] if active else tok["accent_text"], True))
            if lbl_txt:
                rail_lines.append((lbl_txt, 15.0, tok["on_accent"] if active else tok["ink"], True))
            _write_card_lines(
                rail,
                rail_lines or [("", 15.0, tok["ink"], True)],
                font_name=font_name, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, margin_pt=8.0,
            )
            created.append(rail)
            mods = [str(m) for m in (layer.get("modules") or [layer.get("body") or ""]) if str(m).strip()] or [""]
            mgap = 12.0
            mw = (mod_w_total - mgap * (len(mods) - 1)) / len(mods)
            for j, m_txt in enumerate(mods):
                mx = mod_x0 + j * (mw + mgap)
                mc = _add_card(
                    slide, mx, ry, mw, row_h, px, py,
                    fill_hex=tok["accent_tint"] if active else tok["surface"],
                    border_hex=tok["accent"] if active else tok["hairline"],
                    border_pt=1.8 if active else 1.0,
                    name=f"{prefix}layer-{i}-m{j}",
                )
                _write_card_lines(
                    mc,
                    [(m_txt, 14.0, tok["ink"], True)],
                    font_name=font_name, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, margin_pt=6.0,
                )
                created.append(mc)

    elif kind == "matrix":
        x_label = str(spec.get("x_label") or "").strip()
        y_label = str(spec.get("y_label") or "").strip()
        left_pad = 44.0 if y_label else 0.0
        bot_pad = 36.0 if x_label else 0.0
        mw = max(180.0, w - left_pad)
        mh = max(140.0, area_h - bot_pad)
        gap = 18.0
        cw = (mw - gap) / 2.0
        ch = (mh - gap) / 2.0
        mx0 = x + left_pad
        mid_x = mx0 + cw + gap / 2.0
        mid_y = top_y + ch + gap / 2.0
        created.append(_add_arrow_connector(slide, mid_x, top_y, mid_x, top_y + mh, px, py, color_hex=tok["hairline"], width_pt=1.2, arrow=False, name=f"{prefix}axis-v"))
        created.append(_add_arrow_connector(slide, mx0, mid_y, mx0 + mw, mid_y, px, py, color_hex=tok["hairline"], width_pt=1.2, arrow=False, name=f"{prefix}axis-h"))
        if x_label:
            xl = slide.shapes.add_textbox(round(mx0 * px), round((top_y + mh + 4.0) * py), max(1, round(mw * px)), max(1, round(32.0 * py)))
            xl.name = f"{prefix}xlabel"
            _write_card_lines(xl, [(x_label, 14.0, tok["muted"], True)], font_name=font_name, align=PP_ALIGN.CENTER, margin_pt=2.0)
            created.append(xl)
        if y_label:
            yl = slide.shapes.add_textbox(round(x * px), round((top_y + mh * 0.25) * py), max(1, round(40.0 * px)), max(1, round(mh * 0.5 * py)))
            yl.name = f"{prefix}ylabel"
            _write_card_lines(yl, [(y_label, 14.0, tok["muted"], True)], font_name=font_name, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, margin_pt=1.0)
            created.append(yl)
        for idx, it in enumerate(items):
            r_idx, c_idx = divmod(idx, 2)
            qx = mx0 + c_idx * (cw + gap)
            qy = top_y + r_idx * (ch + gap)
            active = idx == hl
            card = _add_card(
                slide, qx, qy, cw, ch, px, py,
                fill_hex=tok["accent_tint"] if active else tok["surface"],
                border_hex=tok["accent"] if active else tok["hairline"],
                border_pt=2.0 if active else 1.0,
                name=f"{prefix}{idx}",
            )
            lines: list[tuple[str, float, str, bool]] = []
            if it.get("tag"):
                lines.append((str(it["tag"]), 14.0, tok["accent_text"] if active else tok["muted"], True))
            lines.append((str(it.get("title") or ""), 16.0, tok["ink"], True))
            if it.get("body"):
                lines.append((str(it["body"]), 14.0, tok["muted"], False))
            _write_card_lines(card, lines, font_name=font_name, margin_pt=10.0)
            created.append(card)

    elif kind == "timeline":
        n = len(items)
        axis_y = top_y + max(60.0, area_h * 0.28)
        step = w / n
        x_start = x + step * 0.5
        x_end = x + step * (n - 0.5)
        created.append(_add_arrow_connector(slide, x_start, axis_y, x_end, axis_y, px, py, color_hex=tok["hairline"], width_pt=2.2, arrow=False, name=f"{prefix}axis"))
        card_top = axis_y + 30.0
        card_h = max(96.0, (top_y + area_h) - card_top)
        for i, it in enumerate(items):
            cx = x + step * (i + 0.5)
            active = i == hl
            d = 24.0 if active else 18.0
            dot = slide.shapes.add_shape(
                MSO_SHAPE.OVAL, round((cx - d / 2.0) * px), round((axis_y - d / 2.0) * py),
                max(1, round(d * px)), max(1, round(d * py)),
            )
            dot.name = f"{prefix}node-{i}"
            dot.fill.solid()
            dot.fill.fore_color.rgb = RGBColor.from_string(tok["accent"] if active else tok["surface"])
            dot.line.color.rgb = RGBColor.from_string(tok["accent"] if active else tok["ink"])
            dot.line.width = Pt(2.0)
            _clear_shadow(dot)
            created.append(dot)

            date_w = max(90.0, step - 12.0)
            dt = slide.shapes.add_textbox(round((cx - date_w / 2.0) * px), round((axis_y - 52.0) * py), max(1, round(date_w * px)), max(1, round(34.0 * py)))
            dt.name = f"{prefix}date-{i}"
            date_txt = str(it.get("date") or it.get("tag") or f"阶段 {i + 1}")
            _write_card_lines(dt, [(date_txt, 14.0, tok["accent_text"] if active else tok["muted"], True)], font_name=font_name, align=PP_ALIGN.CENTER, margin_pt=2.0)
            created.append(dt)

            cw = max(110.0, step - 16.0)
            card = _add_card(
                slide, cx - cw / 2.0, card_top, cw, card_h, px, py,
                fill_hex=tok["accent_tint"] if active else tok["surface"],
                border_hex=tok["accent"] if active else tok["hairline"],
                border_pt=2.0 if active else 1.0,
                name=f"{prefix}{i}",
            )
            _write_card_lines(
                card,
                [
                    (str(it.get("title") or ""), 15.0, tok["ink"], True),
                    (str(it.get("body") or ""), 14.0, tok["muted"], False),
                ],
                font_name=font_name, margin_pt=8.0,
            )
            created.append(card)
    elif kind in EXTRA_DIAGRAM_KINDS:
        created.extend(
            add_extra_native_diagram(
                kind, slide, spec, tok, x, top_y, w, area_h, px, py, hl, font_name, prefix,
                helpers={
                    "add_card": _add_card,
                    "add_arrow": _add_arrow_connector,
                    "write_lines": _write_card_lines,
                    "apply_font": _apply_font,
                    "clear_shadow": _clear_shadow,
                },
            )
        )

    return created
