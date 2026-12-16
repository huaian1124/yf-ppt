"""整稿视觉节奏与叙事版型体检引擎（纯 Python 标准库，兼容 python -S）。

严守审美底线：
- 只输出非阻断建议（advisories），绝不按固定卡片数、圆角或色数机械打分；
- 仅在真正出现连续高密度纯文字堆砌、无呼吸曲线或重心单侧长连漂移时提示节奏调整。
"""
from __future__ import annotations

import math
from typing import Any

ARCHETYPES: tuple[str, ...] = (
    "cover",
    "divider",
    "data",
    "diagram",
    "media",
    "compare",
    "statement",
    "finale",
    "content",
)
_ARCHETYPE_SET: frozenset[str] = frozenset(ARCHETYPES)


def _safe_int(value: Any, default: int = 0) -> int:
    if isinstance(value, bool) or value is None:
        return default
    if isinstance(value, (int, float)):
        if isinstance(value, float) and not math.isfinite(value):
            return default
        return int(value)
    try:
        parsed = float(str(value).strip())
        return int(parsed) if math.isfinite(parsed) else default
    except (ValueError, TypeError):
        return default


def _safe_float(value: Any, default: float | None = None) -> float | None:
    if isinstance(value, bool) or value is None:
        return default
    if isinstance(value, (int, float)):
        val = float(value)
        return val if math.isfinite(val) else default
    try:
        val = float(str(value).strip())
        return val if math.isfinite(val) else default
    except (ValueError, TypeError):
        return default


def classify_density(char_count: int, object_count: int = 0) -> str:
    """按可见字符量与视觉对象数估计单页信息密度（low / medium / high）。"""
    chars = max(0, _safe_int(char_count, 0))
    objs = max(0, _safe_int(object_count, 0))
    if chars >= 240 or objs >= 12:
        return "high"
    if chars <= 70 and objs <= 4:
        return "low"
    return "medium"


def classify_slide_archetype(
    slide_info: dict[str, Any] | None,
    index: int = 1,
    total: int = 1,
) -> str:
    """根据显式标签或结构信号推断单页版型角色。"""
    if not isinstance(slide_info, dict):
        return "content"
    explicit = str(slide_info.get("archetype") or "").strip().lower()
    if explicit in _ARCHETYPE_SET:
        return explicit

    chars = max(0, _safe_int(slide_info.get("char_count"), 0))
    text_boxes = max(0, _safe_int(slide_info.get("text_box_count"), 0))
    max_pt = _safe_float(slide_info.get("max_font_pt"), 0.0) or 0.0
    has_chart = bool(slide_info.get("has_chart"))
    has_table = bool(slide_info.get("has_table"))
    has_diagram = bool(slide_info.get("has_diagram"))
    has_media = bool(slide_info.get("has_media"))
    is_compare = bool(slide_info.get("is_compare"))
    is_cover = bool(slide_info.get("is_cover"))
    is_finale = bool(slide_info.get("is_finale"))
    has_decision = bool(slide_info.get("has_decision"))
    has_defense = bool(slide_info.get("has_defense"))

    if is_cover or (index == 1 and chars <= 110 and not has_chart and not has_table and not has_diagram):
        return "cover"
    if is_finale or has_decision or has_defense:
        return "finale"
    if has_chart or has_table:
        return "data"
    if has_diagram:
        return "diagram"
    if is_compare:
        return "compare"
    if total >= 2 and index == total and chars <= 140:
        return "finale"
    if has_media and chars <= 130:
        return "media"
    if chars <= 45 and text_boxes <= 2:
        return "divider" if index < total else "statement"
    if chars <= 75 and max_pt >= 42.0:
        return "statement"
    return "content"


def audit_deck_rhythm(slides_info: list[dict[str, Any]] | None) -> dict[str, Any]:
    """执行全稿视觉节奏与呼吸感体检，仅输出非阻断 advisories。"""
    if not isinstance(slides_info, list) or not slides_info:
        return {
            "archetypes": [],
            "density_curve": [],
            "advisories": [],
            "unique_archetypes": 0,
            "summary": "无页面可供节奏体检。",
        }

    total = len(slides_info)
    archetypes: list[str] = []
    density_curve: list[str] = []
    center_xs: list[float | None] = []
    pages: list[int] = []

    for idx, raw in enumerate(slides_info, start=1):
        info = raw if isinstance(raw, dict) else {}
        page = _safe_int(info.get("page"), idx)
        pages.append(page)
        arch = classify_slide_archetype(info, index=idx, total=total)
        chars = _safe_int(info.get("char_count"), 0)
        objs = _safe_int(info.get("object_count"), _safe_int(info.get("text_box_count"), 0))
        dens = str(info.get("density") or "").strip().lower()
        if dens not in ("low", "medium", "high"):
            dens = classify_density(chars, objs)
        archetypes.append(arch)
        density_curve.append(dens)

        cx = _safe_float(info.get("center_x_ratio"), None)
        center_xs.append(cx if (cx is not None and 0.0 <= cx <= 1.0) else None)

    advisories: list[dict[str, Any]] = []

    inner_start = 1 if total >= 3 else 0
    inner_end = total - 1 if total >= 3 else total

    mono_run: list[int] = []
    for i in range(inner_start, inner_end):
        if archetypes[i] == "content" and density_curve[i] == "high":
            mono_run.append(pages[i])
        else:
            if len(mono_run) >= 3:
                advisories.append({
                    "code": "rhythm-monotony",
                    "pages": list(mono_run),
                    "message": f"P{', P'.join(map(str, mono_run))} 连续为高密度纯文字页，建议穿插图表、原生图解或留白陈述页拉开节奏。",
                })
            mono_run = []
    if len(mono_run) >= 3:
        advisories.append({
            "code": "rhythm-monotony",
            "pages": list(mono_run),
            "message": f"P{', P'.join(map(str, mono_run))} 连续为高密度纯文字页，建议穿插图表、原生图解或留白陈述页拉开节奏。",
        })

    fat_run: list[int] = []
    for i in range(total):
        if density_curve[i] == "high":
            fat_run.append(pages[i])
        else:
            if len(fat_run) >= 4:
                advisories.append({
                    "code": "rhythm-density-fatigue",
                    "pages": list(fat_run),
                    "message": f"P{', P'.join(map(str, fat_run))} 连续 {len(fat_run)} 页信息密度偏高，建议增加章节幕封或单结论呼吸页。",
                })
            fat_run = []
    if len(fat_run) >= 4:
        advisories.append({
            "code": "rhythm-density-fatigue",
            "pages": list(fat_run),
            "message": f"P{', P'.join(map(str, fat_run))} 连续 {len(fat_run)} 页信息密度偏高，建议增加章节幕封或单结论呼吸页。",
        })

    skew_dir: str | None = None
    skew_run: list[int] = []

    def _flush_skew() -> None:
        if len(skew_run) >= 4 and skew_dir is not None:
            side_cn = "左侧" if skew_dir == "left" else "右侧"
            advisories.append({
                "code": "rhythm-balance-drift",
                "pages": list(skew_run),
                "message": f"P{', P'.join(map(str, skew_run))} 视觉重心连续偏向{side_cn}，可结合 .layout-asym.is-reversed 或居中构图平衡节拍。",
            })

    for i in range(inner_start, inner_end):
        cx = center_xs[i]
        cur_dir = "left" if (cx is not None and cx < 0.36) else ("right" if (cx is not None and cx > 0.64) else None)
        if cur_dir is not None and cur_dir == skew_dir:
            skew_run.append(pages[i])
        else:
            _flush_skew()
            skew_dir = cur_dir
            skew_run = [pages[i]] if cur_dir is not None else []
    _flush_skew()

    unique_count = len(set(archetypes))
    if total >= 5:
        inner_archs = archetypes[inner_start:inner_end]
        dom_ratio = 0.0
        if inner_archs:
            counts_map: dict[str, int] = {}
            for a in inner_archs:
                counts_map[a] = counts_map.get(a, 0) + 1
            dom_ratio = max(counts_map.values()) / float(len(inner_archs))
        if unique_count <= 2 or (len(inner_archs) >= 3 and dom_ratio >= 0.8):
            advisories.append({
                "code": "rhythm-uniform-skeleton",
                "pages": list(pages[inner_start:inner_end]),
                "message": f"全稿 {total} 页仅含 {unique_count} 类版型或内页高度同构（主骨架占比 {dom_ratio:.0%}），建议穿插数据图、原生图解、全幅画面或留白金句页破局变奏。",
            })

    summary = f"共 {total} 页，识别 {unique_count} 类版型，发现 {len(advisories)} 项非阻断节奏建议。"
    return {
        "archetypes": archetypes,
        "density_curve": density_curve,
        "advisories": advisories,
        "unique_archetypes": unique_count,
        "summary": summary,
    }
