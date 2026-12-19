#!/usr/bin/env python3
"""yf-ppt 场景版式配方与纯 Morph 跨页锚点自动编排器（100% 纯标准库）。

本模块将经过真机验证的中式高审美无框排版体系封装为 8 套可组合版式配方：
- cover-dusk-push
- editorial-push
- xuan-rail-editorial
- mist-gallery-focus
- obsidian-arc-kpi
- asym-compare
- data-focus
- finale-fade

支持通过 `python -S` 独立运行，零第三方依赖。
"""

from __future__ import annotations

import argparse
import html
import json
import math
import sys
from pathlib import Path
from typing import Any

# ---------------------------------------------------------------------------
# 字体栈与全局画布常量（严格遵守 1920x1080 基准与字号底线）
# ---------------------------------------------------------------------------

CANVAS_WIDTH = 1920
CANVAS_HEIGHT = 1080

FONT_CSS_VARS = (
    "--font-display:'Noto Serif SC',serif;"
    "--font-sans:'Noto Sans SC',sans-serif;"
    "--font-num:'Bahnschrift',sans-serif;"
)

FONT_DISPLAY = "var(--font-display, 'Noto Serif SC', serif)"
FONT_SANS = "var(--font-sans, 'Noto Sans SC', sans-serif)"
FONT_NUM = "var(--font-num, 'Bahnschrift', sans-serif)"

DEFAULT_RAIL_TABS: tuple[str, str, str] = ("序章 · 立意", "中篇 · 器象", "终章 · 定策")

# ---------------------------------------------------------------------------
# 4 套中式高审美氛围色板（全文字层级 WCAG >= 4.5:1）
# ---------------------------------------------------------------------------

ATMOSPHERE_TOKENS: dict[str, dict[str, Any]] = {
    "cinema-dusk": {
        "name": "cinema-dusk",
        "label": "暮色映画",
        "is_dark": True,
        "bg": "#12151C",
        "surface": "#1A1F29",
        "surface_alt": "#232936",
        "text": "#F2EEE7",
        "text_secondary": "#B8C0CC",
        "text_muted": "#969FAD",
        "accent": "#C9A46A",
        "accent_secondary": "#8E9FB3",
        "hairline": "rgba(242, 238, 231, 0.22)",
        "hairline_strong": "rgba(201, 164, 106, 0.58)",
        "scrim_start": "rgba(18, 21, 28, 0.94)",
        "scrim_mid": "rgba(18, 21, 28, 0.72)",
        "scrim_end": "rgba(18, 21, 28, 0.10)",
        "fallback_gradient": "linear-gradient(135deg, #222938 0%, #171B24 48%, #2B241C 100%)",
    },
    "xuan-paper": {
        "name": "xuan-paper",
        "label": "暖宣墨韵",
        "is_dark": False,
        "bg": "#F5F0E6",
        "surface": "#ECE4D5",
        "surface_alt": "#E3D9C6",
        "text": "#1F1B17",
        "text_secondary": "#5A5248",
        "text_muted": "#665E53",
        "accent": "#A83B2D",
        "accent_secondary": "#6F5B3E",
        "hairline": "rgba(31, 27, 23, 0.18)",
        "hairline_strong": "rgba(168, 59, 45, 0.65)",
        "scrim_start": "rgba(245, 240, 230, 0.95)",
        "scrim_mid": "rgba(245, 240, 230, 0.76)",
        "scrim_end": "rgba(245, 240, 230, 0.08)",
        "fallback_gradient": "linear-gradient(145deg, #DDD2BE 0%, #EFE8DA 52%, #C9B99F 100%)",
    },
    "apple-mist": {
        "name": "apple-mist",
        "label": "银雾澄光",
        "is_dark": False,
        "bg": "#F6F7F9",
        "surface": "#ECEFF3",
        "surface_alt": "#E2E6EC",
        "text": "#16191F",
        "text_secondary": "#505764",
        "text_muted": "#5B6270",
        "accent": "#2F5D7C",
        "accent_secondary": "#7C5C3E",
        "hairline": "rgba(22, 25, 31, 0.16)",
        "hairline_strong": "rgba(47, 93, 124, 0.58)",
        "scrim_start": "rgba(246, 247, 249, 0.95)",
        "scrim_mid": "rgba(246, 247, 249, 0.74)",
        "scrim_end": "rgba(246, 247, 249, 0.08)",
        "fallback_gradient": "linear-gradient(135deg, #DDE3EC 0%, #F1F3F7 50%, #C7D1DE 100%)",
    },
    "obsidian-silver": {
        "name": "obsidian-silver",
        "label": "黑银弧光",
        "is_dark": True,
        "bg": "#0E1013",
        "surface": "#16191F",
        "surface_alt": "#1F242C",
        "text": "#F4F5F7",
        "text_secondary": "#A4ACB8",
        "text_muted": "#8E97A6",
        "accent": "#D4DAE3",
        "accent_secondary": "#B89763",
        "hairline": "rgba(244, 245, 247, 0.20)",
        "hairline_strong": "rgba(212, 218, 227, 0.60)",
        "scrim_start": "rgba(14, 16, 19, 0.96)",
        "scrim_mid": "rgba(14, 16, 19, 0.76)",
        "scrim_end": "rgba(14, 16, 19, 0.14)",
        "fallback_gradient": "linear-gradient(135deg, #232830 0%, #12151A 52%, #2A2E35 100%)",
    },
    "swiss-grid": {
        "name": "swiss-grid",
        "label": "瑞士网格",
        "is_dark": False,
        "bg": "#F7F7F5",
        "surface": "#EFEFEB",
        "surface_alt": "#E5E5DF",
        "text": "#111111",
        "text_secondary": "#4A4A48",
        "text_muted": "#5C5C58",
        "accent": "#002FA7",
        "accent_secondary": "#B83B1D",
        "hairline": "rgba(17, 17, 17, 0.16)",
        "hairline_strong": "rgba(0, 47, 167, 0.72)",
        "scrim_start": "rgba(247, 247, 245, 0.96)",
        "scrim_mid": "rgba(247, 247, 245, 0.78)",
        "scrim_end": "rgba(247, 247, 245, 0.10)",
        "fallback_gradient": "linear-gradient(135deg, #ECECE7 0%, #F7F7F5 52%, #E2E6F0 100%)",
    },
}

# ---------------------------------------------------------------------------
# 10 套标准版式配方目录（含 8 套中式高审美 + 2 套瑞士国际主义高对比配方）
# ---------------------------------------------------------------------------

RECIPE_CATALOG: dict[str, dict[str, Any]] = {
    "cover-dusk-push": {
        "name": "cover-dusk-push",
        "role": "cover",
        "default_palette": "cinema-dusk",
        "morph_anchors": ["scene-bg", "accent-rule"],
        "description": "封面全幅微推：1920x1080 全幅实景 + 单向左渐隐遮罩 + 112px 衬线巨标题 + 发丝装饰线 + 32px 副题",
        "requires_image": True,
    },
    "editorial-push": {
        "name": "editorial-push",
        "role": "narrative",
        "default_palette": "cinema-dusk",
        "morph_anchors": ["scene-bg", "stage-canvas", "accent-rule"],
        "description": "全幅 1.12x 微推进正文：负坐标全幅景深推进 + 单向遮罩 + 64px 衬线大标 + 2 条发丝线分隔条目",
        "requires_image": True,
    },
    "xuan-rail-editorial": {
        "name": "xuan-rail-editorial",
        "role": "chapter_editorial",
        "default_palette": "xuan-paper",
        "morph_anchors": ["stage-canvas", "rail-track", "rail-thumb", "hero-plate"],
        "description": "宣纸三栏导轨：左侧暖宣纸底板 + 顶部 3 节导轨 + 80px 章节号 + 56px 主标 + 朱红线框印章 + 右侧竖幅图",
        "requires_image": True,
    },
    "mist-gallery-focus": {
        "name": "mist-gallery-focus",
        "role": "gallery",
        "default_palette": "apple-mist",
        "morph_anchors": ["rail-track", "rail-thumb", "hero-plate", "dial-photo"],
        "description": "银雾对称展台 C 位聚焦：导轨滑移第 2 节 + 居中 900x540 主图 + 左右对称 360x390 配图 + 底部图注论点",
        "requires_image": True,
    },
    "obsidian-arc-kpi": {
        "name": "obsidian-arc-kpi",
        "role": "kpi_highlight",
        "default_palette": "obsidian-silver",
        "morph_anchors": ["rail-track", "rail-thumb", "dial-photo", "dial-ring"],
        "description": "黑银弧盘核心指标：导轨滑移第 3 节 + 76px 主标 + 3 行发丝线指标行 + 贴边半圆裁切图 + 同心辐射刻度双环 SVG",
        "requires_image": True,
    },
    "asym-compare": {
        "name": "asym-compare",
        "role": "diagram_compare",
        "default_palette": "xuan-paper",
        "morph_anchors": ["rail-track", "rail-thumb", "accent-rule"],
        "description": "非对称双栏架构/图解页：顶部导轨 + 左侧核心论点与发丝线要点 + 右侧原生结构图解 DOM 槽位",
        "requires_image": False,
    },
    "data-focus": {
        "name": "data-focus",
        "role": "data_insight",
        "default_palette": "apple-mist",
        "morph_anchors": ["rail-track", "rail-thumb", "accent-rule"],
        "description": "出版级数据结论页：顶部导轨 + 左侧核心数字与要点（支持 data-yf-value 与可选公式槽位）+ 右侧原生图表槽位",
        "requires_image": False,
    },
    "finale-fade": {
        "name": "finale-fade",
        "role": "finale_decision",
        "default_palette": "obsidian-silver",
        "morph_anchors": ["dial-photo", "accent-rule"],
        "description": "暮色/黑银收尾决策页：右侧 840x1080 渐隐实景图 + 左侧 72px 结语主标 + 3 条含行动/责任/时间的发丝线决策条目",
        "requires_image": True,
    },
    "swiss-data-poster": {
        "name": "swiss-data-poster",
        "role": "swiss_poster",
        "default_palette": "swiss-grid",
        "morph_anchors": ["stage-canvas", "rail-track", "rail-thumb", "accent-rule"],
        "description": "瑞士国际主义大字报数据页：克莱因蓝 4px 秩序横条 + 124px 巨幅数据焦点 + 底部 3 栏纯发丝线证据网格",
        "requires_image": False,
    },
    "swiss-split-grid": {
        "name": "swiss-split-grid",
        "role": "swiss_split",
        "default_palette": "swiss-grid",
        "morph_anchors": ["stage-canvas", "rail-track", "rail-thumb", "accent-rule"],
        "description": "瑞士国际主义非对称分栏页：左栏粗黑无衬线大标 + 克莱因蓝编号索引条，右栏支持图表/图解/实拍或 2x2 指标规格网",
        "requires_image": False,
    },
}


# ---------------------------------------------------------------------------
# 安全转义与辅助构建工具
# ---------------------------------------------------------------------------

def _esc(value: Any) -> str:
    """对任意文本执行 HTML 转义，并将显式换行安全转换为 <br/>。"""
    if value is None:
        return ""
    text = str(value).replace("\r\n", "\n").replace("\r", "\n")
    return html.escape(text, quote=True).replace("\n", "<br/>")


def _esc_attr(value: Any) -> str:
    """对 HTML 属性值执行严格转义（不含换行标签）。"""
    if value is None:
        return ""
    text = str(value).replace("\r", " ").replace("\n", " ").strip()
    return html.escape(text, quote=True)


def _estimate_title_lines(text: Any, font_px: float, box_w: float) -> int:
    """估算标题折行数（兼容显式 \\n 与中英文宽度），让装饰细线与下文纵坐标紧贴不留大断层。"""
    raw = str(text or "").strip()
    if not raw:
        return 1
    total_lines = 0
    for seg in raw.splitlines():
        seg = seg.strip()
        if not seg:
            continue
        est_w = sum(font_px * (1.04 if ord(ch) > 127 else 0.58) for ch in seg)
        total_lines += max(1, int(math.ceil(est_w / max(1.0, box_w))))
    return max(1, min(3, total_lines))


def _resolve_palette(palette_name: str | None, fallback: str) -> dict[str, Any]:
    """解析色板 token，未知名称安全回退至配方默认色板。"""
    key = (palette_name or "").strip().lower()
    if key in ATMOSPHERE_TOKENS:
        return ATMOSPHERE_TOKENS[key]
    return ATMOSPHERE_TOKENS[fallback]


def _get_rail_tabs(spec: dict[str, Any], deck_meta: dict[str, Any]) -> list[str]:
    """获取 3 节顶部进度导轨标签，始终保证长度为 3。"""
    raw = spec.get("rail_tabs") or deck_meta.get("rail_tabs") or list(DEFAULT_RAIL_TABS)
    if not isinstance(raw, (list, tuple)):
        raw = list(DEFAULT_RAIL_TABS)
    tabs = [str(item).strip() for item in raw if str(item).strip()]
    while len(tabs) < 3:
        tabs.append(DEFAULT_RAIL_TABS[len(tabs)])
    return tabs[:3]


def _render_media_layer(
    image_src: str | None,
    *,
    morph_id: str,
    style: str,
    palette: dict[str, Any],
    alt: str = "",
    extra_attrs: str = "",
    fallback_variant: int = 0,
) -> str:
    """渲染实景图层；当无外图时自动降级为纯 CSS 几何光影底板，保持 Morph 锚点完整。"""
    clean_src = str(image_src).strip() if image_src else ""
    attrs = f' data-morph-id="{_esc_attr(morph_id)}"'
    if extra_attrs:
        attrs += f" {extra_attrs.strip()}"

    if clean_src:
        return (
            f'<img{attrs} src="{_esc_attr(clean_src)}" alt="{_esc_attr(alt)}" '
            f'style="{style}object-fit:cover;display:block;" />'
        )

    # 无图高审美纯 CSS 几何光影降级（零破图 <img>）
    accent = palette["accent"]
    accent2 = palette["accent_secondary"]
    base_grad = palette["fallback_gradient"]
    if fallback_variant == 1:
        overlay = (
            f"radial-gradient(circle at 72% 38%, {accent}33 0%, transparent 56%), "
            f"radial-gradient(circle at 26% 78%, {accent2}2B 0%, transparent 52%), "
            f"{base_grad}"
        )
    elif fallback_variant == 2:
        overlay = (
            f"radial-gradient(circle at 30% 45%, {accent}2E 0%, transparent 58%), "
            f"linear-gradient(160deg, {palette['surface_alt']} 0%, {palette['bg']} 100%)"
        )
    else:
        overlay = (
            f"radial-gradient(circle at 78% 42%, {accent}38 0%, transparent 52%), "
            f"radial-gradient(circle at 18% 82%, {accent2}24 0%, transparent 50%), "
            f"{base_grad}"
        )

    return f'<div{attrs} aria-hidden="true" style="{style}background:{overlay};"></div>'


def _render_rail_header(
    *,
    palette: dict[str, Any],
    tabs: list[str],
    active_index: int,
    eyebrow: str,
) -> str:
    """渲染顶部 3 节进度导轨（rail-track + rail-thumb）与不折行右上角眉题。"""
    idx = max(0, min(2, int(active_index)))
    track_left = 104
    seg_width = 240
    track_width = seg_width * 3
    thumb_left = track_left + idx * seg_width

    tab_nodes: list[str] = []
    for i, label in enumerate(tabs):
        is_active = i == idx
        color = palette["text"] if is_active else palette["text_secondary"]
        weight = "600" if is_active else "400"
        left = track_left + i * seg_width
        tab_nodes.append(
            f'<div style="position:absolute;left:{left}px;top:44px;width:{seg_width - 16}px;'
            f'font-family:{FONT_SANS};font-size:24px;line-height:1.2;font-weight:{weight};'
            f'color:{color};white-space:nowrap;overflow:hidden;text-overflow:ellipsis;">'
            f'{_esc(label)}</div>'
        )

    eyebrow_html = (
        f'<div style="position:absolute;left:1256px;top:44px;width:560px;'
        f'font-family:{FONT_SANS};font-size:24px;line-height:1.2;letter-spacing:0.08em;'
        f'color:{palette["text_secondary"]};white-space:nowrap;text-align:right;'
        f'overflow:hidden;text-overflow:ellipsis;">{_esc(eyebrow)}</div>'
    )

    track_html = (
        f'<div data-morph-id="rail-track" style="position:absolute;left:{track_left}px;'
        f'top:88px;width:{track_width}px;height:2px;background:{palette["hairline"]};"></div>'
    )
    thumb_html = (
        f'<div data-morph-id="rail-thumb" style="position:absolute;left:{thumb_left}px;'
        f'top:87px;width:{seg_width}px;height:4px;background:{palette["accent"]};"></div>'
    )
    return "\n  ".join(tab_nodes + [eyebrow_html, track_html, thumb_html])


def _render_footer(
    *,
    palette: dict[str, Any],
    footer_text: str,
    page: int,
    total: int,
    high_contrast_page_num: bool = False,
) -> str:
    """渲染统一左下角页脚与右下角锁定母版页码（24px）。"""
    page_str = f"{page:02d} / {max(1, total):02d}"
    num_color = palette["text"] if high_contrast_page_num else palette["text_secondary"]
    return (
        f'<div style="position:absolute;left:104px;top:984px;width:1200px;'
        f'font-family:{FONT_SANS};font-size:24px;line-height:1.2;letter-spacing:0.04em;'
        f'color:{palette["text_secondary"]};white-space:nowrap;overflow:hidden;'
        f'text-overflow:ellipsis;">{_esc(footer_text)}</div>\n'
        f'  <div style="position:absolute;left:1696px;top:984px;width:120px;'
        f'font-family:{FONT_NUM};font-size:24px;line-height:1.2;letter-spacing:0.06em;'
        f'text-align:right;color:{num_color};white-space:nowrap;">'
        f'{_esc(page_str)}</div>'
    )


def _build_dial_ring_svg(palette: dict[str, Any]) -> str:
    """生成精确同心于画布 (1920, 540) 的辐射刻度双环内联 SVG（105°..255° 避开上下画布边缘与页码区）。"""
    cx = 480.0
    cy = 480.0
    r_outer = 420.0
    r_inner = 386.0
    stroke_solid = palette["hairline_strong"]
    stroke_dash = palette["hairline"]
    tick_color = palette["text_secondary"]
    dot_color = palette["text"]

    ticks: list[str] = []
    # 在左半圆 105°..255° 生成外延法向刻度线，每 10° 一条，每 30° 加长强调，彻底避开画布上下边缘
    for deg in range(105, 256, 10):
        rad = math.radians(deg)
        is_major = (deg % 30) == 0
        r0 = r_outer
        r1 = r_outer + (22.0 if is_major else 11.0)
        x1 = cx + r0 * math.cos(rad)
        y1 = cy + r0 * math.sin(rad)
        x2 = cx + r1 * math.cos(rad)
        y2 = cy + r1 * math.sin(rad)
        sw = "2.2" if is_major else "1.2"
        op = "0.85" if is_major else "0.45"
        ticks.append(
            f'<line x1="{x1:.1f}" y1="{y1:.1f}" x2="{x2:.1f}" y2="{y2:.1f}" '
            f'stroke="{tick_color}" stroke-width="{sw}" stroke-opacity="{op}" />'
        )

    # 9 点钟方向（180°）指示白点
    dot_x = cx - r_outer
    dot_y = cy
    ticks_str = "".join(ticks)
    return (
        f'<div data-morph-id="dial-ring" style="position:absolute;left:1440px;top:60px;'
        f'width:960px;height:960px;pointer-events:none;">'
        f'<svg viewBox="0 0 960 960" width="960" height="960" xmlns="http://www.w3.org/2000/svg">'
        f'<circle cx="480" cy="480" r="{r_outer:.0f}" fill="none" stroke="{stroke_solid}" stroke-width="1.6" />'
        f'<circle cx="480" cy="480" r="{r_inner:.0f}" fill="none" stroke="{stroke_dash}" '
        f'stroke-width="1.2" stroke-dasharray="6 10" />'
        f'{ticks_str}'
        f'<circle cx="{dot_x:.1f}" cy="{dot_y:.1f}" r="7" fill="{dot_color}" />'
        f'<circle cx="{dot_x:.1f}" cy="{dot_y:.1f}" r="14" fill="none" stroke="{dot_color}" '
        f'stroke-width="1.2" stroke-opacity="0.45" />'
        f'</svg></div>'
    )


def _normalize_items(
    raw_items: Any,
    defaults: list[dict[str, str]],
    limit: int,
) -> list[dict[str, str]]:
    """将字符串列表或字典列表标准化为条目结构。"""
    if not isinstance(raw_items, list) or not raw_items:
        return defaults[:limit]
    out: list[dict[str, str]] = []
    for idx, entry in enumerate(raw_items[:limit], start=1):
        if isinstance(entry, dict):
            out.append(
                {
                    "index": str(entry.get("index") or f"{idx:02d}"),
                    "heading": str(entry.get("heading") or entry.get("title") or entry.get("label") or f"要点 {idx:02d}"),
                    "body": str(entry.get("body") or entry.get("desc") or entry.get("text") or ""),
                    "meta": str(entry.get("meta") or entry.get("owner") or ""),
                }
            )
        else:
            out.append(
                {
                    "index": f"{idx:02d}",
                    "heading": f"要点 {idx:02d}",
                    "body": str(entry),
                    "meta": "",
                }
            )
    return out


def _wrap_slide_html(
    *,
    page: int,
    palette: dict[str, Any],
    recipe: str,
    body_inner: str,
    extra_style: str = "",
) -> str:
    """封装单页完整 HTML 片段，并自动注入纯 Morph 过渡头注释（零通配重置，不干扰原生图表/图解内边距）。"""
    header_payload: dict[str, Any] = {
        "slide_number": page,
        "bg": palette["bg"],
    }
    if page > 1:
        header_payload["transition"] = "morph"
    header_comment = f"<!-- slide: {json.dumps(header_payload, ensure_ascii=False)} -->"
    style_tag = f"<style>.cn-canvas h1,.cn-canvas h2,.cn-canvas h3,.cn-canvas p{{margin:0;}}{extra_style}</style>\n"

    return (
        f"{header_comment}\n"
        f"{style_tag}"
        f'<div class="cn-canvas" data-recipe="{_esc_attr(recipe)}" '
        f'style="position:relative;width:{CANVAS_WIDTH}px;height:{CANVAS_HEIGHT}px;'
        f'overflow:hidden;box-sizing:border-box;background:{palette["bg"]};color:{palette["text"]};'
        f'{FONT_CSS_VARS}font-family:{FONT_SANS};">\n'
        f"  {body_inner}\n"
        f"</div>\n"
    )


# ---------------------------------------------------------------------------
# 8 套配方独立渲染器
# ---------------------------------------------------------------------------

def _render_cover_dusk_push(
    spec: dict[str, Any],
    palette: dict[str, Any],
    page: int,
    total: int,
    deck_meta: dict[str, Any],
) -> tuple[str, list[str]]:
    title = spec.get("title") or deck_meta.get("title") or "造物与留白"
    subtitle = spec.get("subtitle") or deck_meta.get("subtitle") or "以克制的空间秩序，让核心叙事自然浮现"
    eyebrow = spec.get("eyebrow") or deck_meta.get("eyebrow") or "ANNUAL DESIGN EDITION"
    footer_text = spec.get("footer") or deck_meta.get("footer") or deck_meta.get("title") or "YF-PPT"
    image_src = spec.get("image")

    bg_media = _render_media_layer(
        image_src,
        morph_id="scene-bg",
        style="position:absolute;left:0px;top:0px;width:1920px;height:1080px;",
        palette=palette,
        alt=str(title),
        fallback_variant=0,
    )
    scrim = (
        f'<div style="position:absolute;left:0px;top:0px;width:1920px;height:1080px;'
        f'background:linear-gradient(90deg, {palette["scrim_start"]} 0%, '
        f'{palette["scrim_mid"]} 46%, {palette["scrim_end"]} 100%);"></div>'
    )
    eyebrow_el = (
        f'<div style="position:absolute;left:104px;top:64px;width:960px;'
        f'font-family:{FONT_NUM};font-size:24px;line-height:1.2;letter-spacing:0.18em;'
        f'color:{palette["accent"]};white-space:nowrap;overflow:hidden;text-overflow:ellipsis;">'
        f'{_esc(eyebrow)}</div>'
    )
    title_lines = _estimate_title_lines(title, 112.0, 1180.0)
    title_top = 344 if title_lines == 1 else 296
    rule_top = title_top + int(round(title_lines * 112.0 * 1.16)) + 28
    sub_top = rule_top + 36
    title_el = (
        f'<h1 style="position:absolute;left:104px;top:{title_top}px;width:1180px;'
        f'font-family:{FONT_DISPLAY};font-size:112px;line-height:1.14;font-weight:600;'
        f'letter-spacing:0.02em;color:{palette["text"]};">{_esc(title)}</h1>'
    )
    rule_el = (
        f'<div data-morph-id="accent-rule" style="position:absolute;left:104px;top:{rule_top}px;'
        f'width:160px;height:2px;background:{palette["accent"]};"></div>'
    )
    subtitle_el = (
        f'<p style="position:absolute;left:104px;top:{sub_top}px;width:940px;'
        f'font-family:{FONT_SANS};font-size:32px;line-height:1.5;font-weight:400;'
        f'color:{palette["text_secondary"]};">{_esc(subtitle)}</p>'
    )
    footer_el = _render_footer(
        palette=palette, footer_text=str(footer_text), page=page, total=total, high_contrast_page_num=True
    )

    body = "\n  ".join([bg_media, scrim, eyebrow_el, title_el, rule_el, subtitle_el, footer_el])
    return body, ["scene-bg", "accent-rule"]


def _render_editorial_push(
    spec: dict[str, Any],
    palette: dict[str, Any],
    page: int,
    total: int,
    deck_meta: dict[str, Any],
) -> tuple[str, list[str]]:
    title = spec.get("title") or "删繁就简，保留决定性的叙事张力"
    eyebrow = spec.get("eyebrow") or deck_meta.get("eyebrow") or "CHAPTER 01 · PERSPECTIVE"
    footer_text = spec.get("footer") or deck_meta.get("footer") or deck_meta.get("title") or "YF-PPT"
    image_src = spec.get("image")
    items = _normalize_items(
        spec.get("items"),
        [
            {
                "index": "01",
                "heading": "去框化视觉呼吸",
                "body": "以发丝线与留白建立信息层级，避免卡片嵌套带来的视觉割裂。",
                "meta": "",
            },
            {
                "index": "02",
                "heading": "跨页连续景深",
                "body": "全幅背景以 1.12 倍率平缓推近，让视线自然过渡到核心论点。",
                "meta": "",
            },
        ],
        limit=3,
    )

    bg_style = (
        "position:absolute;left:-115px;top:-65px;width:2150px;height:1210px;"
        if image_src
        else "position:absolute;left:0px;top:0px;width:1920px;height:1080px;"
    )
    bg_media = _render_media_layer(
        image_src,
        morph_id="scene-bg",
        style=bg_style,
        palette=palette,
        alt=str(title),
        fallback_variant=1 if not image_src else 0,
    )
    stage_mask = (
        f'<div data-morph-id="stage-canvas" style="position:absolute;left:0px;top:0px;'
        f'width:1920px;height:1080px;background:linear-gradient(90deg, '
        f'{palette["scrim_start"]} 0%, {palette["scrim_mid"]} 56%, '
        f'{palette["scrim_end"]} 100%);"></div>'
    )
    eyebrow_el = (
        f'<div style="position:absolute;left:104px;top:64px;width:820px;'
        f'font-family:{FONT_NUM};font-size:24px;line-height:1.2;letter-spacing:0.14em;'
        f'color:{palette["accent"]};white-space:nowrap;">{_esc(eyebrow)}</div>'
    )
    title_lines = _estimate_title_lines(title, 64.0, 1180.0)
    rule_top = 172 + int(round(title_lines * 64.0 * 1.24)) + 22
    title_el = (
        f'<h2 style="position:absolute;left:104px;top:172px;width:1180px;'
        f'font-family:{FONT_DISPLAY};font-size:64px;line-height:1.24;font-weight:600;'
        f'color:{palette["text"]};">{_esc(title)}</h2>'
    )
    rule_el = (
        f'<div data-morph-id="accent-rule" style="position:absolute;left:104px;top:{rule_top}px;'
        f'width:120px;height:2px;background:{palette["accent"]};"></div>'
    )

    item_blocks: list[str] = []
    is_three = len(items) >= 3
    base_y = rule_top + (34 if is_three else 44)
    step_y = 186 if is_three else 188
    item_w = 1140 if is_three else (980 if image_src else 960)
    for idx, item in enumerate(items):
        y = base_y + idx * step_y
        item_blocks.append(
            f'<div style="position:absolute;left:104px;top:{y}px;width:{item_w}px;'
            f'border-top:1px solid {palette["hairline"]};padding-top:{16 if is_three else 20}px;">'
            f'<div style="font-family:{FONT_DISPLAY};font-size:{32 if is_three else 34}px;line-height:1.3;'
            f'font-weight:600;color:{palette["text"]};margin-bottom:{8 if is_three else 10}px;">'
            f'<span style="font-family:{FONT_NUM};color:{palette["accent"]};letter-spacing:0.08em;">'
            f'{_esc(item["index"])}&#8194;·&#8194;</span>{_esc(item["heading"])}</div>'
            f'<p style="font-family:{FONT_SANS};font-size:28px;line-height:{1.44 if is_three else 1.5};'
            f'color:{palette["text_secondary"]};">{_esc(item["body"])}</p>'
            f'</div>'
        )

    right_summary: list[str] = []
    if not image_src:
        tabs = _get_rail_tabs(spec, deck_meta)
        summary_lead = str(spec.get("subtitle") or deck_meta.get("subtitle") or "紧扣核心痛点与结构化目标，构建端到端交付闭环。")
        tab_rows = "".join(
            f'<div style="font-family:{FONT_SANS};font-size:28px;line-height:1.45;'
            f'color:{palette["text"] if ti == 0 else palette["text_secondary"]};'
            f'font-weight:{"600" if ti == 0 else "400"};margin-top:10px;">'
            f'<span style="font-family:{FONT_NUM};color:{palette["accent"]};">0{ti + 1}</span>&#8194;{_esc(tb)}</div>'
            for ti, tb in enumerate(tabs[:3])
        )
        right_summary.append(
            f'<div style="position:absolute;left:1184px;top:{base_y}px;width:632px;'
            f'border-left:2px solid {palette["accent"]};padding-left:36px;">'
            f'<div style="font-family:{FONT_NUM};font-size:28px;letter-spacing:0.12em;'
            f'color:{palette["accent"]};margin-bottom:14px;">DOCUMENT BRIEF · 01 — 0{len(tabs[:3])}</div>'
            f'<p style="font-family:{FONT_SANS};font-size:28px;line-height:1.5;color:{palette["text"]};'
            f'margin-bottom:24px;">{_esc(summary_lead)}</p>'
            f'<div style="border-top:1px solid {palette["hairline"]};padding-top:14px;">{tab_rows}</div>'
            f'</div>'
        )

    footer_el = _render_footer(palette=palette, footer_text=str(footer_text), page=page, total=total)
    body = "\n  ".join([bg_media, stage_mask, eyebrow_el, title_el, rule_el] + item_blocks + right_summary + [footer_el])
    return body, ["scene-bg", "stage-canvas", "accent-rule"]


def _render_xuan_rail_editorial(
    spec: dict[str, Any],
    palette: dict[str, Any],
    page: int,
    total: int,
    deck_meta: dict[str, Any],
) -> tuple[str, list[str]]:
    section_num = str(spec.get("section_number") or f"{max(1, page - 1):02d}")
    title = spec.get("title") or "器物有度，留白见章"
    seal_text = str(spec.get("seal") or "造物")
    eyebrow = spec.get("eyebrow") or deck_meta.get("eyebrow") or "SECTION I · CRAFT & ORDER"
    footer_text = spec.get("footer") or deck_meta.get("footer") or deck_meta.get("title") or "YF-PPT"
    tabs = _get_rail_tabs(spec, deck_meta)
    active_tab = int(spec.get("rail_index", 0))
    image_src = spec.get("image")

    items = _normalize_items(
        spec.get("items"),
        [
            {
                "index": "一",
                "heading": "暖宣底色承载长文阅读",
                "body": "低饱和纸面纹理与深墨正文保持高对比度，长时间宣讲不刺眼。",
                "meta": "",
            },
            {
                "index": "二",
                "heading": "三栏节奏与印章落款",
                "body": "顶部进度导轨标定章节坐标，朱红线框印章形成克制的视觉重心。",
                "meta": "",
            },
        ],
        limit=3,
    )

    stage_plate = (
        f'<div data-morph-id="stage-canvas" style="position:absolute;left:0px;top:0px;'
        f'width:1240px;height:1080px;background:{palette["bg"]};"></div>'
    )
    rail_html = _render_rail_header(
        palette=palette, tabs=tabs, active_index=active_tab, eyebrow=str(eyebrow)
    )
    sec_num_el = (
        f'<div style="position:absolute;left:104px;top:172px;width:160px;'
        f'font-family:{FONT_NUM};font-size:80px;line-height:1.0;font-weight:600;'
        f'color:{palette["accent"]};">{_esc(section_num)}</div>'
    )
    seal_el = (
        f'<div class="seal-mark" style="position:absolute;left:282px;top:186px;'
        f'padding:6px 14px;border:2px solid {palette["accent"]};border-radius:4px;'
        f'font-family:{FONT_DISPLAY};font-size:28px;line-height:1.1;letter-spacing:0.16em;'
        f'color:{palette["accent"]};white-space:nowrap;">{_esc(seal_text)}</div>'
    )
    title_el = (
        f'<h2 style="position:absolute;left:104px;top:276px;width:960px;'
        f'font-family:{FONT_DISPLAY};font-size:56px;line-height:1.26;font-weight:600;'
        f'color:{palette["text"]};">{_esc(title)}</h2>'
    )

    item_blocks: list[str] = []
    start_y = 446
    gap_y = 158 if len(items) == 3 else 210
    for idx, item in enumerate(items):
        y = start_y + idx * gap_y
        item_blocks.append(
            f'<div style="position:absolute;left:104px;top:{y}px;width:960px;'
            f'border-top:1px solid {palette["hairline"]};padding-top:18px;">'
            f'<div style="font-family:{FONT_DISPLAY};font-size:30px;line-height:1.3;'
            f'font-weight:600;color:{palette["text"]};margin-bottom:8px;">'
            f'<span style="color:{palette["accent"]};">{_esc(item["index"])}&#8194;·&#8194;</span>'
            f'{_esc(item["heading"])}</div>'
            f'<p style="font-family:{FONT_SANS};font-size:28px;line-height:1.5;'
            f'color:{palette["text_secondary"]};">{_esc(item["body"])}</p>'
            f'</div>'
        )

    hero_plate = _render_media_layer(
        image_src,
        morph_id="hero-plate",
        style="position:absolute;left:1184px;top:140px;width:632px;height:792px;",
        palette=palette,
        alt=str(title),
        fallback_variant=1,
    )
    footer_el = _render_footer(palette=palette, footer_text=str(footer_text), page=page, total=total)

    body = "\n  ".join(
        [stage_plate, rail_html, sec_num_el, seal_el, title_el] + item_blocks + [hero_plate, footer_el]
    )
    return body, ["stage-canvas", "rail-track", "rail-thumb", "hero-plate"]


def _render_mist_gallery_focus(
    spec: dict[str, Any],
    palette: dict[str, Any],
    page: int,
    total: int,
    deck_meta: dict[str, Any],
) -> tuple[str, list[str]]:
    title = spec.get("title") or "对称展台与焦点凝视"
    caption = spec.get("caption") or spec.get("subtitle") or "居中主画幅与双侧等距配图建立稳定视觉三角，右幅自然承接后续弧盘转场。"
    eyebrow = spec.get("eyebrow") or deck_meta.get("eyebrow") or "SECTION II · GALLERY FOCUS"
    footer_text = spec.get("footer") or deck_meta.get("footer") or deck_meta.get("title") or "YF-PPT"
    tabs = _get_rail_tabs(spec, deck_meta)
    active_tab = int(spec.get("rail_index", 1))

    hero_img = spec.get("image")
    side_images = spec.get("side_images") if isinstance(spec.get("side_images"), list) else []
    left_img = side_images[0] if len(side_images) >= 1 else None
    right_img = side_images[1] if len(side_images) >= 2 else None

    rail_html = _render_rail_header(
        palette=palette, tabs=tabs, active_index=active_tab, eyebrow=str(eyebrow)
    )
    title_el = (
        f'<h2 style="position:absolute;left:104px;top:122px;width:1712px;'
        f'font-family:{FONT_DISPLAY};font-size:60px;line-height:1.18;font-weight:600;'
        f'text-align:center;color:{palette["text"]};">{_esc(title)}</h2>'
    )

    # 黄金对称三图：主图 840x520 (left:540, top:232)，左右等大副图 340x400 (left:104 / 1476, top:292)，内外间距均为 96–104px
    hero_el = _render_media_layer(
        hero_img,
        morph_id="hero-plate",
        style="position:absolute;left:540px;top:232px;width:840px;height:520px;",
        palette=palette,
        alt=str(title),
        fallback_variant=1,
    )
    left_el = _render_media_layer(
        left_img,
        morph_id="gallery-left",
        style="position:absolute;left:104px;top:292px;width:340px;height:400px;",
        palette=palette,
        alt="左侧细节图",
        fallback_variant=2,
    )
    right_el = _render_media_layer(
        right_img,
        morph_id="dial-photo",
        style="position:absolute;left:1476px;top:292px;width:340px;height:400px;",
        palette=palette,
        alt="右侧承接图",
        fallback_variant=0,
    )

    caption_wrap = (
        f'<div style="position:absolute;left:104px;top:798px;width:1712px;'
        f'border-top:1px solid {palette["hairline"]};padding-top:24px;text-align:center;">'
        f'<p style="font-family:{FONT_SANS};font-size:29px;line-height:1.5;'
        f'color:{palette["text_secondary"]};">{_esc(caption)}</p>'
        f'</div>'
    )
    stage_plate = (
        f'<div data-morph-id="stage-canvas" style="position:absolute;left:0px;top:0px;'
        f'width:1920px;height:1080px;background:{palette["bg"]};"></div>'
    )
    footer_el = _render_footer(palette=palette, footer_text=str(footer_text), page=page, total=total)

    body = "\n  ".join([stage_plate, rail_html, title_el, left_el, hero_el, right_el, caption_wrap, footer_el])
    return body, ["stage-canvas", "rail-track", "rail-thumb", "hero-plate", "dial-photo"]


def _render_obsidian_arc_kpi(
    spec: dict[str, Any],
    palette: dict[str, Any],
    page: int,
    total: int,
    deck_meta: dict[str, Any],
) -> tuple[str, list[str]]:
    title = spec.get("title") or "关键指标与跃升刻度"
    eyebrow = spec.get("eyebrow") or deck_meta.get("eyebrow") or "SECTION III · CORE METRICS"
    footer_text = spec.get("footer") or deck_meta.get("footer") or deck_meta.get("title") or "YF-PPT"
    tabs = _get_rail_tabs(spec, deck_meta)
    active_tab = int(spec.get("rail_index", 2))
    image_src = spec.get("image")

    raw_metrics = spec.get("metrics")
    default_metrics = [
        {"value": "98.4%", "label": "首稿版面零溢流达标率，减少人工微调成本"},
        {"value": "3.6x", "label": "跨页 Morph 视觉连贯性评分较传统切页显著提升"},
        {"value": "14pt+", "label": "全稿正文与图注字号底线，远距投屏清晰可读"},
    ]
    metrics: list[dict[str, str]] = []
    if isinstance(raw_metrics, list) and raw_metrics:
        for item in raw_metrics[:3]:
            if isinstance(item, dict):
                metrics.append(
                    {
                        "value": str(item.get("value") or item.get("num") or "--"),
                        "label": str(item.get("label") or item.get("desc") or item.get("body") or ""),
                    }
                )
            else:
                metrics.append({"value": str(item), "label": ""})
    else:
        metrics = default_metrics

    rail_html = _render_rail_header(
        palette=palette, tabs=tabs, active_index=active_tab, eyebrow=str(eyebrow)
    )
    title_lines = _estimate_title_lines(title, 80.0, 1120.0)
    title_el = (
        f'<h2 style="position:absolute;left:104px;top:148px;width:1120px;'
        f'font-family:{FONT_DISPLAY};font-size:80px;line-height:1.18;font-weight:600;'
        f'color:{palette["text"]};">{_esc(title)}</h2>'
    )

    metric_rows: list[str] = []
    start_y = 296 if title_lines == 1 else 388
    row_step = 180 if title_lines == 1 else 166
    for idx, m in enumerate(metrics):
        y = start_y + idx * row_step
        metric_rows.append(
            f'<div style="position:absolute;left:104px;top:{y}px;width:1160px;height:150px;'
            f'border-top:1px solid {palette["hairline"]};padding-top:24px;">'
            f'<div style="position:absolute;left:0px;top:26px;width:280px;'
            f'font-family:{FONT_NUM};font-size:52px;line-height:1.1;font-weight:700;'
            f'color:{palette["accent"]};white-space:nowrap;">{_esc(m["value"])}</div>'
            f'<div style="position:absolute;left:312px;top:30px;width:840px;'
            f'font-family:{FONT_SANS};font-size:28px;line-height:1.5;'
            f'color:{palette["text_secondary"]};">{_esc(m["label"])}</div>'
            f'</div>'
        )

    dial_photo = _render_media_layer(
        image_src,
        morph_id="dial-photo",
        style=(
            "position:absolute;left:1544px;top:164px;width:376px;height:752px;"
            "border-radius:376px 0 0 376px;overflow:hidden;"
        ),
        palette=palette,
        alt="右侧弧盘配图",
        extra_attrs='data-yf-crop="semicircle-right"',
        fallback_variant=0,
    )
    dial_ring = _build_dial_ring_svg(palette)
    dial_readout: list[str] = []
    if not image_src and metrics:
        hero_m = metrics[0]
        short_lbl = str(hero_m.get("label") or "核心基准").split("（")[0].split("(")[0].strip()[:12] or "核心基准"
        dial_readout.append(
            f'<div style="position:absolute;left:1586px;top:430px;width:292px;text-align:center;">'
            f'<div style="font-family:{FONT_NUM};font-size:66px;line-height:1.05;font-weight:700;'
            f'color:{palette["text"]};letter-spacing:0.01em;white-space:nowrap;">{_esc(hero_m["value"])}</div>'
            f'<div style="width:64px;height:2px;background:{palette["accent"]};margin:16px auto 14px auto;"></div>'
            f'<div style="font-family:{FONT_SANS};font-size:28px;line-height:1.35;'
            f'color:{palette["text_secondary"]};">{_esc(short_lbl)}</div>'
            f'</div>'
        )
    stage_plate = (
        f'<div data-morph-id="stage-canvas" style="position:absolute;left:0px;top:112px;'
        f'width:1360px;height:968px;background:{palette["bg"]};"></div>'
    )
    footer_el = _render_footer(
        palette=palette, footer_text=str(footer_text), page=page, total=total, high_contrast_page_num=True
    )

    body = "\n  ".join([stage_plate, rail_html, title_el] + metric_rows + [dial_photo, dial_ring] + dial_readout + [footer_el])
    return body, ["stage-canvas", "rail-track", "rail-thumb", "dial-photo", "dial-ring"]


def _render_asym_compare(
    spec: dict[str, Any],
    palette: dict[str, Any],
    page: int,
    total: int,
    deck_meta: dict[str, Any],
) -> tuple[str, list[str]]:
    title = spec.get("title") or "非对称双栏架构演进"
    eyebrow = spec.get("eyebrow") or deck_meta.get("eyebrow") or "ARCHITECTURE & STRUCTURE"
    footer_text = spec.get("footer") or deck_meta.get("footer") or deck_meta.get("title") or "YF-PPT"
    tabs = _get_rail_tabs(spec, deck_meta)
    active_tab = int(spec.get("rail_index", 1))
    raw_diagram = spec.get("diagram")
    diagram_id = str(
        raw_diagram.get("id") if isinstance(raw_diagram, dict) and raw_diagram.get("id")
        else (raw_diagram if isinstance(raw_diagram, str) and raw_diagram.strip() else f"diagram-s{page:02d}")
    )

    items = _normalize_items(
        spec.get("items"),
        [
            {
                "index": "01",
                "heading": "左文右图非对称均衡",
                "body": "左侧提炼 3 条关键判断，右侧留出完整原生结构图解画布。",
                "meta": "",
            },
            {
                "index": "02",
                "heading": "零卡片套娃设计",
                "body": "仅以发丝线区分论点层级，避免厚重底框与右侧图解抢夺注意力。",
                "meta": "",
            },
        ],
        limit=3,
    )

    rail_html = _render_rail_header(
        palette=palette, tabs=tabs, active_index=active_tab, eyebrow=str(eyebrow)
    )
    title_lines = _estimate_title_lines(title, 52.0, 600.0)
    rule_top = 156 + int(round(title_lines * 52.0 * 1.24)) + 24
    title_el = (
        f'<h2 style="position:absolute;left:104px;top:156px;width:600px;'
        f'font-family:{FONT_DISPLAY};font-size:52px;line-height:1.24;font-weight:600;'
        f'color:{palette["text"]};">{_esc(title)}</h2>'
    )
    rule_el = (
        f'<div data-morph-id="accent-rule" style="position:absolute;left:104px;top:{rule_top}px;'
        f'width:96px;height:2px;background:{palette["accent"]};"></div>'
    )

    item_blocks: list[str] = []
    start_y = rule_top + 42
    step_y = 200 if len(items) == 3 else 248
    for idx, item in enumerate(items):
        y = start_y + idx * step_y
        item_blocks.append(
            f'<div style="position:absolute;left:104px;top:{y}px;width:596px;'
            f'border-top:1px solid {palette["hairline"]};padding-top:18px;">'
            f'<div style="font-family:{FONT_DISPLAY};font-size:30px;line-height:1.3;'
            f'font-weight:600;color:{palette["text"]};margin-bottom:8px;">'
            f'<span style="font-family:{FONT_NUM};color:{palette["accent"]};">'
            f'{_esc(item["index"])}&#8194;·&#8194;</span>{_esc(item["heading"])}</div>'
            f'<p style="font-family:{FONT_SANS};font-size:28px;line-height:1.48;'
            f'color:{palette["text_secondary"]};">{_esc(item["body"])}</p>'
            f'</div>'
        )

    stage_panel = (
        f'<div data-morph-id="stage-canvas" style="position:absolute;left:0px;top:112px;'
        f'width:720px;height:968px;background:{palette["surface"]};"></div>'
    )
    diagram_slot = (
        f'<div data-yf-native-diagram="{_esc_attr(diagram_id)}" '
        f'style="position:absolute;left:760px;top:156px;width:1056px;height:780px;"></div>'
    )
    footer_el = _render_footer(palette=palette, footer_text=str(footer_text), page=page, total=total)

    body = "\n  ".join([stage_panel, rail_html, title_el, rule_el] + item_blocks + [diagram_slot, footer_el])
    return body, ["stage-canvas", "rail-track", "rail-thumb", "accent-rule"]


def _render_data_focus(
    spec: dict[str, Any],
    palette: dict[str, Any],
    page: int,
    total: int,
    deck_meta: dict[str, Any],
) -> tuple[str, list[str]]:
    title = spec.get("title") or "核心数据结论与趋势验证"
    eyebrow = spec.get("eyebrow") or deck_meta.get("eyebrow") or "DATA EVIDENCE & INSIGHT"
    footer_text = spec.get("footer") or deck_meta.get("footer") or deck_meta.get("title") or "YF-PPT"
    tabs = _get_rail_tabs(spec, deck_meta)
    active_tab = int(spec.get("rail_index", 2))

    raw_chart = spec.get("chart")
    chart_id = str(
        raw_chart.get("id") if isinstance(raw_chart, dict) and raw_chart.get("id")
        else (raw_chart if isinstance(raw_chart, str) and raw_chart.strip() else f"chart-s{page:02d}")
    )
    chart_mode = str(spec.get("chart_mode") or "native").strip().lower()
    chart_attr = "data-yf-advanced-chart" if chart_mode == "advanced" else "data-yf-native-chart"

    headline_value = str(spec.get("headline_value") or "+42.8%")
    headline_label = str(spec.get("headline_label") or "核心效能同比净提升")
    value_key = str(spec.get("value_key") or "").strip()
    raw_math = spec.get("math_block")
    math_block = str(
        raw_math.get("id") if isinstance(raw_math, dict) and raw_math.get("id")
        else (raw_math if isinstance(raw_math, str) else "")
    ).strip()

    items = _normalize_items(
        spec.get("items"),
        [
            {
                "index": "01",
                "heading": "趋势拐点明确",
                "body": "在第四季度完成结构优化后，单位产出保持连续上行。",
                "meta": "",
            },
            {
                "index": "02",
                "heading": "方差收敛可控",
                "body": "核心样本波动幅度收窄至目标区间内，具备规模复制基础。",
                "meta": "",
            },
        ],
        limit=2,
    )

    rail_html = _render_rail_header(
        palette=palette, tabs=tabs, active_index=active_tab, eyebrow=str(eyebrow)
    )
    title_lines = _estimate_title_lines(title, 48.0, 600.0)
    rule_top = 144 + int(round(title_lines * 48.0 * 1.24)) + 20
    kpi_top = rule_top + 26
    title_el = (
        f'<h2 style="position:absolute;left:104px;top:144px;width:600px;'
        f'font-family:{FONT_DISPLAY};font-size:48px;line-height:1.24;font-weight:600;'
        f'color:{palette["text"]};">{_esc(title)}</h2>'
    )
    rule_el = (
        f'<div data-morph-id="accent-rule" style="position:absolute;left:104px;top:{rule_top}px;'
        f'width:96px;height:2px;background:{palette["accent"]};"></div>'
    )

    val_bind = f' data-yf-value="{_esc_attr(value_key)}"' if value_key else ""
    kpi_block = (
        f'<div style="position:absolute;left:104px;top:{kpi_top}px;width:596px;">'
        f'<div{val_bind} style="font-family:{FONT_NUM};font-size:76px;line-height:1.05;'
        f'font-weight:700;color:{palette["accent"]};white-space:nowrap;">'
        f'{_esc(headline_value)}</div>'
        f'<div style="font-family:{FONT_SANS};font-size:28px;line-height:1.38;'
        f'color:{palette["text"]};margin-top:8px;">{_esc(headline_label)}</div>'
        f'</div>'
    )

    item_blocks: list[str] = []
    start_y = kpi_top + 168
    step_y = 160 if math_block else 192
    for idx, item in enumerate(items):
        y = start_y + idx * step_y
        item_blocks.append(
            f'<div style="position:absolute;left:104px;top:{y}px;width:596px;'
            f'border-top:1px solid {palette["hairline"]};padding-top:14px;">'
            f'<div style="font-family:{FONT_DISPLAY};font-size:29px;line-height:1.3;'
            f'font-weight:600;color:{palette["text"]};margin-bottom:6px;">{_esc(item["heading"])}</div>'
            f'<p style="font-family:{FONT_SANS};font-size:28px;line-height:1.42;'
            f'color:{palette["text_secondary"]};">{_esc(item["body"])}</p>'
            f'</div>'
        )

    math_nodes: list[str] = []
    if math_block:
        math_top = max(784, start_y + len(items) * step_y + 12)
        math_nodes.append(
            f'<div style="position:absolute;left:104px;top:{math_top - 10}px;width:596px;'
            f'height:1px;background:{palette["hairline"]};"></div>'
        )
        math_nodes.append(
            f'<div data-yf-math="{_esc_attr(math_block)}" '
            f'style="position:absolute;left:104px;top:{math_top}px;width:596px;height:132px;"></div>'
        )

    stage_panel = (
        f'<div data-morph-id="stage-canvas" style="position:absolute;left:0px;top:112px;'
        f'width:700px;height:968px;background:{palette["surface"]};"></div>'
    )
    chart_title_text = (
        str(raw_chart.get("title") or "").strip() if isinstance(raw_chart, dict) else str(spec.get("chart_title") or "").strip()
    )
    chart_header_nodes: list[str] = []
    chart_top = 176
    if chart_title_text:
        chart_header_nodes.append(
            f'<div style="position:absolute;left:760px;top:148px;width:1056px;'
            f'font-family:{FONT_DISPLAY};font-size:30px;line-height:1.3;font-weight:600;'
            f'color:{palette["text"]};">{_esc(chart_title_text)}</div>'
        )
        chart_top = 204
    chart_slot = (
        f'<div {chart_attr}="{_esc_attr(chart_id)}" '
        f'style="position:absolute;left:760px;top:{chart_top}px;width:1056px;height:{932 - chart_top}px;"></div>'
    )
    footer_el = _render_footer(palette=palette, footer_text=str(footer_text), page=page, total=total)

    body = "\n  ".join(
        [stage_panel, rail_html, title_el, rule_el, kpi_block] + item_blocks + math_nodes + chart_header_nodes + [chart_slot, footer_el]
    )
    return body, ["stage-canvas", "rail-track", "rail-thumb", "accent-rule"]


def _render_finale_fade(
    spec: dict[str, Any],
    palette: dict[str, Any],
    page: int,
    total: int,
    deck_meta: dict[str, Any],
) -> tuple[str, list[str]]:
    title = spec.get("title") or "落地共识与下一阶段行动"
    eyebrow = spec.get("eyebrow") or deck_meta.get("eyebrow") or "FINALE · DECISION & ACTION"
    footer_text = spec.get("footer") or deck_meta.get("footer") or deck_meta.get("title") or "YF-PPT"
    image_src = spec.get("image")

    items = _normalize_items(
        spec.get("items"),
        [
            {
                "index": "01",
                "heading": "方案定稿与评审冻结",
                "body": "产品与设计团队于本周五前完成主视觉定版并同步全员执行。",
                "meta": "负责人：设计总监 · 截止：T+3 日",
            },
            {
                "index": "02",
                "heading": "试点交付与指标校验",
                "body": "工程团队在两周内完成首批核心页面接入与真机渲染验收。",
                "meta": "负责人：架构组 · 截止：T+14 日",
            },
            {
                "index": "03",
                "heading": "全面推广与复盘迭代",
                "body": "月末汇总对比度与排版良率数据，形成下一季度升级路线。",
                "meta": "负责人：项目 PMO · 截止：月末",
            },
        ],
        limit=3,
    )

    right_photo = _render_media_layer(
        image_src,
        morph_id="dial-photo",
        style="position:absolute;left:1080px;top:0px;width:840px;height:1080px;",
        palette=palette,
        alt=str(title),
        fallback_variant=0,
    )
    right_scrim_end = "rgba(14,16,19,0.42)" if palette.get("is_dark", True) else palette["scrim_mid"]
    fade_mask = (
        f'<div style="position:absolute;left:1040px;top:0px;width:880px;height:1080px;'
        f'background:linear-gradient(90deg, {palette["bg"]} 0%, '
        f'{palette["scrim_mid"]} 42%, {right_scrim_end} 100%);"></div>'
    )
    eyebrow_el = (
        f'<div style="position:absolute;left:104px;top:64px;width:920px;'
        f'font-family:{FONT_NUM};font-size:24px;line-height:1.2;letter-spacing:0.16em;'
        f'color:{palette["accent"]};white-space:nowrap;">{_esc(eyebrow)}</div>'
    )
    title_lines = _estimate_title_lines(title, 72.0, 940.0)
    rule_top = 136 + int(round(title_lines * 72.0 * 1.18)) + 26
    title_el = (
        f'<h2 style="position:absolute;left:104px;top:136px;width:940px;'
        f'font-family:{FONT_DISPLAY};font-size:72px;line-height:1.18;font-weight:600;'
        f'color:{palette["text"]};">{_esc(title)}</h2>'
    )
    rule_el = (
        f'<div data-morph-id="accent-rule" style="position:absolute;left:104px;top:{rule_top}px;'
        f'width:128px;height:2px;background:{palette["accent"]};"></div>'
    )

    action_blocks: list[str] = []
    start_y = rule_top + 40
    step_y = 188 if title_lines == 1 else 172
    for idx, item in enumerate(items):
        y = start_y + idx * step_y
        meta_line = (
            f'<div style="font-family:{FONT_SANS};font-size:28px;line-height:1.35;'
            f'color:{palette["accent"]};margin-top:6px;">{_esc(item["meta"])}</div>'
            if item["meta"]
            else ""
        )
        action_blocks.append(
            f'<div style="position:absolute;left:104px;top:{y}px;width:920px;'
            f'border-top:1px solid {palette["hairline"]};padding-top:16px;">'
            f'<div style="font-family:{FONT_DISPLAY};font-size:32px;line-height:1.3;'
            f'font-weight:600;color:{palette["text"]};margin-bottom:6px;">'
            f'<span style="font-family:{FONT_NUM};color:{palette["accent"]};">'
            f'{_esc(item["index"])}&#8194;·&#8194;</span>{_esc(item["heading"])}</div>'
            f'<p style="font-family:{FONT_SANS};font-size:28px;line-height:1.42;'
            f'color:{palette["text_secondary"]};">{_esc(item["body"])}</p>'
            f'{meta_line}'
            f'</div>'
        )

    stage_panel = (
        f'<div data-morph-id="stage-canvas" style="position:absolute;left:0px;top:0px;'
        f'width:1080px;height:1080px;background:{palette["bg"]};"></div>'
    )
    right_accent: list[str] = []
    if not image_src:
        count_label = f"01 — {len(items):02d}"
        right_accent.append(
            f'<div style="position:absolute;left:1184px;top:310px;width:632px;'
            f'border-left:2px solid {palette["accent"]};padding-left:36px;">'
            f'<div style="font-family:{FONT_NUM};font-size:28px;letter-spacing:0.14em;'
            f'color:{palette["accent"]};margin-bottom:18px;">ACTION CADENCE · {_esc(count_label)}</div>'
            f'<div style="font-family:{FONT_DISPLAY};font-size:38px;line-height:1.38;font-weight:600;'
            f'color:{palette["text"]};margin-bottom:20px;">{_esc(deck_meta.get("title") or title)}</div>'
            f'<p style="font-family:{FONT_SANS};font-size:28px;line-height:1.5;color:{palette["text_secondary"]};">'
            f'共锁定 {len(items)} 项核心落地里程碑，按责任人闭环追踪交付结果。</p>'
            f'</div>'
        )
    footer_el = _render_footer(
        palette=palette, footer_text=str(footer_text), page=page, total=total, high_contrast_page_num=True
    )
    body = "\n  ".join(
        [stage_panel, right_photo, fade_mask, eyebrow_el, title_el, rule_el] + action_blocks + right_accent + [footer_el]
    )
    return body, ["stage-canvas", "dial-photo", "accent-rule"]


def _render_swiss_data_poster(
    spec: dict[str, Any],
    palette: dict[str, Any],
    page: int,
    total: int,
    deck_meta: dict[str, Any],
) -> tuple[str, list[str]]:
    title = spec.get("title") or "核心效率与结构性跃升"
    eyebrow = spec.get("eyebrow") or deck_meta.get("eyebrow") or "SWISS DATA POSTER"
    footer_text = spec.get("footer") or deck_meta.get("footer") or deck_meta.get("title") or "YF-PPT"
    tabs = _get_rail_tabs(spec, deck_meta)
    active_tab = int(spec.get("rail_index", 1))

    raw_metrics = spec.get("metrics") if isinstance(spec.get("metrics"), list) else []
    hero_val = str(spec.get("headline_value") or (raw_metrics[0].get("value") if raw_metrics and isinstance(raw_metrics[0], dict) else "") or "98.6%")
    hero_lbl = str(spec.get("headline_label") or (raw_metrics[0].get("label") if raw_metrics and isinstance(raw_metrics[0], dict) else "") or "关键基准指标达成率")

    items = _normalize_items(
        spec.get("items"),
        [
            {"index": "01", "heading": "绝对字号层级", "body": "124px 核心指标与 28px 证据文案拉开清晰视觉重心。", "meta": ""},
            {"index": "02", "heading": "克制秩序发丝线", "body": "以 1px 结构网格线替代冗余卡片底框，保持呼吸留白。", "meta": ""},
            {"index": "03", "heading": "功能性高对比色", "body": "纯黑墨字配克莱因蓝锚点，远距投屏与打印零失真。", "meta": ""},
        ],
        limit=3,
    )

    rail_html = _render_rail_header(
        palette=palette, tabs=tabs, active_index=active_tab, eyebrow=str(eyebrow)
    )
    stage_band = (
        f'<div style="position:absolute;left:0px;top:112px;'
        f'width:1920px;height:408px;background:{palette["surface"]};"></div>'
    )
    # 左侧瑞士秩序纵柱（严格贴合标题与副题高度，零空悬尾段）+ 水平克莱因蓝锚点横条 + 右侧巨幅数据焦点
    title_lines = _estimate_title_lines(title, 54.0, 900.0)
    rule_top = 164 + int(round(title_lines * 54.0 * 1.22)) + 20
    sub_note = str(spec.get("subtitle") or "").strip()
    if not sub_note or sub_note == hero_lbl:
        sub_note = "聚焦实测基准数据与多维结构证据，建立可复核交付标准。"
    sub_lines = _estimate_title_lines(sub_note, 30.0, 880.0)
    sub_top = rule_top + 24
    pillar_h = max(168, (sub_top + int(round(sub_lines * 30.0 * 1.45))) - 164)
    vertical_pillar = (
        f'<div style="position:absolute;left:104px;top:164px;'
        f'width:8px;height:{pillar_h}px;background:{palette["accent"]};"></div>'
    )
    title_el = (
        f'<h2 style="position:absolute;left:140px;top:164px;width:900px;'
        f'font-family:{FONT_SANS};font-size:54px;line-height:1.22;font-weight:700;'
        f'letter-spacing:-0.02em;color:{palette["text"]};">{_esc(title)}</h2>'
    )
    accent_bar = (
        f'<div data-morph-id="accent-rule" style="position:absolute;left:140px;top:{rule_top}px;'
        f'width:112px;height:4px;background:{palette["accent"]};"></div>'
    )
    subtitle_el = (
        f'<p style="position:absolute;left:140px;top:{sub_top}px;width:880px;'
        f'font-family:{FONT_SANS};font-size:30px;line-height:1.45;font-weight:400;'
        f'color:{palette["text_secondary"]};">{_esc(sub_note)}</p>'
    )

    val_bind = f' data-yf-value="{_esc_attr(spec.get("value_key"))}"' if spec.get("value_key") else ""
    hero_block = (
        f'<div style="position:absolute;left:1140px;top:168px;width:676px;text-align:right;">'
        f'<div{val_bind} style="font-family:{FONT_NUM};font-size:124px;line-height:1.0;'
        f'font-weight:700;letter-spacing:-0.03em;color:{palette["accent"]};white-space:nowrap;">'
        f'{_esc(hero_val)}</div>'
        f'<div style="font-family:{FONT_SANS};font-size:28px;line-height:1.38;font-weight:600;'
        f'color:{palette["text"]};margin-top:20px;">{_esc(hero_lbl)}</div>'
        f'</div>'
    )

    # 下半区 2 或 3 栏纯瑞士网格证据列（严格位于上半区色带下方，零边界穿切，全正文 >= 28px）
    col_count = max(2, min(3, len(items)))
    gap = 48
    total_w = 1712
    col_w = int((total_w - gap * (col_count - 1)) / col_count)
    col_blocks: list[str] = []
    for idx, item in enumerate(items[:col_count]):
        x = 104 + idx * (col_w + gap)
        top_border = palette["accent"] if idx == 0 else palette["text"]
        idx_color = palette["accent"] if idx == 0 else palette["text"]
        col_blocks.append(
            f'<div style="position:absolute;left:{x}px;top:564px;width:{col_w}px;'
            f'border-top:3px solid {top_border};padding-top:20px;">'
            f'<div style="font-family:{FONT_NUM};font-size:36px;line-height:1.1;font-weight:700;'
            f'letter-spacing:0.04em;color:{idx_color};">{_esc(item["index"])}</div>'
            f'<div style="font-family:{FONT_SANS};font-size:32px;line-height:1.32;font-weight:700;'
            f'color:{palette["text"]};margin-top:12px;margin-bottom:10px;">{_esc(item["heading"])}</div>'
            f'<p style="font-family:{FONT_SANS};font-size:28px;line-height:1.48;'
            f'color:{palette["text_secondary"]};">{_esc(item["body"])}</p>'
            f'</div>'
        )

    footer_el = _render_footer(
        palette=palette, footer_text=str(footer_text), page=page, total=total, high_contrast_page_num=True
    )
    body = "\n  ".join(
        [stage_band, rail_html, vertical_pillar, title_el, accent_bar, subtitle_el, hero_block] + col_blocks + [footer_el]
    )
    return body, ["rail-track", "rail-thumb", "accent-rule"]


def _render_swiss_split_grid(
    spec: dict[str, Any],
    palette: dict[str, Any],
    page: int,
    total: int,
    deck_meta: dict[str, Any],
) -> tuple[str, list[str]]:
    title = spec.get("title") or "瑞士非对称结构拆解"
    eyebrow = spec.get("eyebrow") or deck_meta.get("eyebrow") or "SWISS GRID SYSTEM"
    footer_text = spec.get("footer") or deck_meta.get("footer") or deck_meta.get("title") or "YF-PPT"
    tabs = _get_rail_tabs(spec, deck_meta)
    active_tab = int(spec.get("rail_index", 1))

    items = _normalize_items(
        spec.get("items"),
        [
            {"index": "01", "heading": "42/58 非对称模数", "body": "左栏承载核心主张与序号锚点，右栏聚焦结构或实证。", "meta": ""},
            {"index": "02", "heading": "零冗余修饰元素", "body": "仅保留发丝分割线与克莱因蓝编号，信息密度高而清爽。", "meta": ""},
            {"index": "03", "heading": "多模态右栏适配", "body": "原生支持结构图解、高阶图表、装裱截图与 2×2 规格网格。", "meta": ""},
        ],
        limit=3,
    )

    rail_html = _render_rail_header(
        palette=palette, tabs=tabs, active_index=active_tab, eyebrow=str(eyebrow)
    )
    stage_left = (
        f'<div data-morph-id="stage-canvas" style="position:absolute;left:0px;top:112px;'
        f'width:760px;height:968px;background:{palette["surface"]};"></div>'
    )
    title_lines = _estimate_title_lines(title, 52.0, 608.0)
    rule_top = 156 + int(round(title_lines * 52.0 * 1.22)) + 20
    title_el = (
        f'<h2 style="position:absolute;left:104px;top:156px;width:608px;'
        f'font-family:{FONT_SANS};font-size:52px;line-height:1.22;font-weight:700;'
        f'letter-spacing:-0.02em;color:{palette["text"]};">{_esc(title)}</h2>'
    )
    rule_el = (
        f'<div data-morph-id="accent-rule" style="position:absolute;left:104px;top:{rule_top}px;'
        f'width:112px;height:4px;background:{palette["accent"]};"></div>'
    )

    item_blocks: list[str] = []
    start_y = rule_top + 38
    step_y = 204 if len(items) == 3 else 252
    for idx, item in enumerate(items):
        y = start_y + idx * step_y
        item_blocks.append(
            f'<div style="position:absolute;left:104px;top:{y}px;width:608px;'
            f'border-top:1px solid {palette["hairline"]};padding-top:16px;">'
            f'<div style="font-family:{FONT_SANS};font-size:30px;line-height:1.3;font-weight:700;'
            f'color:{palette["text"]};margin-bottom:8px;">'
            f'<span style="font-family:{FONT_NUM};color:{palette["accent"]};">{_esc(item["index"])}</span>'
            f'&#8194;{_esc(item["heading"])}</div>'
            f'<p style="font-family:{FONT_SANS};font-size:28px;line-height:1.45;'
            f'color:{palette["text_secondary"]};">{_esc(item["body"])}</p>'
            f'</div>'
        )

    # 右栏灵活内容槽位：diagram > chart > image > 2x2 瑞士规格矩阵
    right_nodes: list[str] = []
    raw_diagram = spec.get("diagram")
    raw_chart = spec.get("chart")
    image_src = spec.get("image")
    if raw_diagram:
        diag_id = str(raw_diagram.get("id") if isinstance(raw_diagram, dict) else raw_diagram)
        right_nodes.append(
            f'<div data-yf-native-diagram="{_esc_attr(diag_id)}" '
            f'style="position:absolute;left:812px;top:156px;width:1004px;height:780px;"></div>'
        )
    elif raw_chart:
        chart_id = str(raw_chart.get("id") if isinstance(raw_chart, dict) else raw_chart)
        chart_mode = str(spec.get("chart_mode") or "native").strip().lower()
        chart_attr = "data-yf-advanced-chart" if chart_mode == "advanced" else "data-yf-native-chart"
        right_nodes.append(
            f'<div {chart_attr}="{_esc_attr(chart_id)}" '
            f'style="position:absolute;left:812px;top:156px;width:1004px;height:780px;"></div>'
        )
    elif image_src:
        right_nodes.append(
            _render_media_layer(
                image_src,
                morph_id="hero-plate",
                style=(
                    f"position:absolute;left:812px;top:156px;width:1004px;height:760px;"
                    f"border:1px solid {palette['hairline']};overflow:hidden;"
                ),
                palette=palette,
                alt="瑞士分栏右幅视觉素材",
            )
        )
    else:
        raw_metrics = spec.get("metrics") if isinstance(spec.get("metrics"), list) else []
        grid_cells: list[dict[str, str]] = []
        for m in raw_metrics[:4]:
            if isinstance(m, dict):
                grid_cells.append({
                    "val": str(m.get("value") or m.get("num") or "--"),
                    "lbl": str(m.get("label") or m.get("title") or "核心维度"),
                    "desc": str(m.get("desc") or m.get("body") or "依据原始资料结构化提取的定量指标。"),
                })
        while len(grid_cells) < 4:
            ci = len(grid_cells)
            src_it = items[ci % len(items)]
            grid_cells.append({
                "val": f"0{ci + 1}",
                "lbl": src_it["heading"],
                "desc": src_it["body"],
            })
        cell_w, cell_h = 480, 356
        for ci, cell in enumerate(grid_cells[:4]):
            cx = 812 + (ci % 2) * (cell_w + 44)
            cy = 156 + (ci // 2) * (cell_h + 44)
            top_border = palette["accent"] if ci == 0 else palette["text"]
            right_nodes.append(
                f'<div style="position:absolute;left:{cx}px;top:{cy}px;width:{cell_w}px;height:{cell_h}px;'
                f'border-top:3px solid {top_border};padding-top:24px;">'
                f'<div style="font-family:{FONT_NUM};font-size:64px;line-height:1.05;font-weight:700;'
                f'color:{palette["accent"] if ci == 0 else palette["text"]};white-space:nowrap;">'
                f'{_esc(cell["val"])}</div>'
                f'<div style="font-family:{FONT_SANS};font-size:30px;line-height:1.32;font-weight:700;'
                f'color:{palette["text"]};margin-top:18px;margin-bottom:10px;">{_esc(cell["lbl"])}</div>'
                f'<p style="font-family:{FONT_SANS};font-size:28px;line-height:1.45;'
                f'color:{palette["text_secondary"]};">{_esc(cell["desc"])}</p>'
                f'</div>'
            )

    footer_el = _render_footer(
        palette=palette, footer_text=str(footer_text), page=page, total=total, high_contrast_page_num=True
    )
    body = "\n  ".join(
        [stage_left, rail_html, title_el, rule_el] + item_blocks + right_nodes + [footer_el]
    )
    return body, ["stage-canvas", "rail-track", "rail-thumb", "accent-rule"]


_RENDERERS = {
    "cover-dusk-push": _render_cover_dusk_push,
    "editorial-push": _render_editorial_push,
    "xuan-rail-editorial": _render_xuan_rail_editorial,
    "mist-gallery-focus": _render_mist_gallery_focus,
    "obsidian-arc-kpi": _render_obsidian_arc_kpi,
    "asym-compare": _render_asym_compare,
    "data-focus": _render_data_focus,
    "finale-fade": _render_finale_fade,
    "swiss-data-poster": _render_swiss_data_poster,
    "swiss-split-grid": _render_swiss_split_grid,
}


# ---------------------------------------------------------------------------
# 公开接口：配方查询、单页渲染、整套脚手架编排
# ---------------------------------------------------------------------------

def list_recipes() -> list[dict[str, Any]]:
    """返回内置版式配方的完整元数据列表。"""
    return [dict(meta) for meta in RECIPE_CATALOG.values()]


def render_recipe_slide(
    recipe: str,
    spec: dict[str, Any],
    *,
    page: int,
    total: int,
    deck_meta: dict[str, Any] | None = None,
) -> tuple[str, dict[str, Any]]:
    """根据指定配方与页面数据渲染单页 HTML，并返回 (slide_html, slide_meta_entry)。"""
    recipe_key = str(recipe).strip()
    if recipe_key not in RECIPE_CATALOG:
        valid = ", ".join(sorted(RECIPE_CATALOG.keys()))
        raise ValueError(f"未知版式配方: {recipe_key!r}，可选配方: {valid}")

    safe_spec = spec if isinstance(spec, dict) else {}
    meta = deck_meta if isinstance(deck_meta, dict) else {}
    catalog_entry = RECIPE_CATALOG[recipe_key]
    palette_name = safe_spec.get("palette") or catalog_entry["default_palette"]
    palette = _resolve_palette(str(palette_name), catalog_entry["default_palette"])

    renderer = _RENDERERS[recipe_key]
    body_inner, anchors = renderer(safe_spec, palette, int(page), max(1, int(total)), meta)
    slide_html = _wrap_slide_html(
        page=int(page),
        palette=palette,
        recipe=recipe_key,
        body_inner=body_inner,
    )

    slide_meta_entry: dict[str, Any] = {
        "slide_number": int(page),
        "file": f"web/slides/s{int(page):02d}.html",
        "recipe": recipe_key,
        "role": catalog_entry["role"],
        "palette": palette["name"],
        "bg": palette["bg"],
        "transition": "morph" if int(page) > 1 else "none",
        "morph_anchors": anchors,
        "title": str(safe_spec.get("title") or f"第 {page} 页"),
        "notes": safe_spec.get("notes") if isinstance(safe_spec.get("notes"), dict) else str(safe_spec.get("notes") or ""),
    }
    raw_sid = safe_spec.get("slide_id") or safe_spec.get("id")
    if raw_sid:
        slide_meta_entry["id"] = str(raw_sid)
    # 透传结构化图表、图解、公式、代码块、动效层与参考来源，支持 build.py first-draft 一步原生合成
    for passthrough_key in ("charts", "advanced_charts", "diagrams", "math_blocks", "code_blocks", "motion_layers", "sources"):
        if safe_spec.get(passthrough_key):
            slide_meta_entry[passthrough_key] = safe_spec[passthrough_key]
    if isinstance(safe_spec.get("chart"), dict):
        target_k = "advanced_charts" if str(safe_spec.get("chart_mode") or "").lower() == "advanced" else "charts"
        slide_meta_entry.setdefault(target_k, []).append(safe_spec["chart"])
    if isinstance(safe_spec.get("diagram"), dict):
        slide_meta_entry.setdefault("diagrams", []).append(safe_spec["diagram"])
    if isinstance(safe_spec.get("math_block"), dict):
        slide_meta_entry.setdefault("math_blocks", []).append(safe_spec["math_block"])
    return slide_html, slide_meta_entry


def scaffold_deck(
    target_dir: Path,
    plan: dict[str, Any],
    *,
    overwrite: bool = False,
) -> dict[str, Any]:
    """依据计划字典一次性生成 web/theme.json、web/slides/s01..sNN.html 与 yf-deck.json。"""
    out_dir = Path(target_dir)
    deck_manifest_path = out_dir / "yf-deck.json"
    if deck_manifest_path.exists() and not overwrite:
        raise FileExistsError(f"目标目录已存在 yf-deck.json，如需覆盖请传 overwrite=True: {deck_manifest_path}")

    safe_plan = plan if isinstance(plan, dict) else {}
    slides_input = safe_plan.get("slides")
    if slides_input is None:
        slides_input = []
    if not isinstance(slides_input, list):
        raise ValueError("plan['slides'] 必须为列表")

    default_palette_name = str(safe_plan.get("palette") or "cinema-dusk")
    deck_palette = _resolve_palette(default_palette_name, "cinema-dusk")
    font_style = str(safe_plan.get("font_style") or "editorial-tech")
    motion = str(safe_plan.get("motion") or "cinematic")

    deck_meta: dict[str, Any] = {
        "title": str(safe_plan.get("title") or "未命名演示文稿"),
        "subtitle": str(safe_plan.get("subtitle") or ""),
        "eyebrow": str(safe_plan.get("eyebrow") or ""),
        "footer": str(safe_plan.get("footer") or safe_plan.get("title") or "YF-PPT"),
        "palette": deck_palette["name"],
        "font_style": font_style,
        "motion": motion,
        "rail_tabs": _get_rail_tabs(safe_plan, {}),
    }

    slides_dir = out_dir / "web" / "slides"
    slides_dir.mkdir(parents=True, exist_ok=True)

    # 写入 web/theme.json
    theme_payload: dict[str, Any] = {
        "schema_version": "3.2.0",
        "canvas": {"width": CANVAS_WIDTH, "height": CANVAS_HEIGHT},
        "palette": deck_palette["name"],
        "font_style": font_style,
        "motion": motion,
        "fonts": {
            "display": "'Noto Serif SC', serif",
            "sans": "'Noto Sans SC', sans-serif",
            "num": "'Bahnschrift', sans-serif",
        },
        "tokens": deck_palette,
        "atmospheres": ATMOSPHERE_TOKENS,
    }
    (out_dir / "web" / "theme.json").write_text(
        json.dumps(theme_payload, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )

    total = len(slides_input)
    slide_entries: list[dict[str, Any]] = []
    used_recipes: list[str] = []

    for idx, slide_spec in enumerate(slides_input, start=1):
        if not isinstance(slide_spec, dict):
            raise ValueError(f"第 {idx} 页配置必须为对象")
        recipe_name = str(slide_spec.get("recipe") or "editorial-push")
        slide_html, meta_entry = render_recipe_slide(
            recipe_name,
            slide_spec,
            page=idx,
            total=total,
            deck_meta=deck_meta,
        )
        slide_file = slides_dir / f"s{idx:02d}.html"
        slide_file.write_text(slide_html, encoding="utf-8")
        slide_entries.append(meta_entry)
        used_recipes.append(recipe_name)

    # 计算相邻页纯 Morph 共享锚点对
    morph_pairs: list[dict[str, Any]] = []
    for i in range(len(slide_entries) - 1):
        a_set = set(slide_entries[i].get("morph_anchors", []))
        b_set = set(slide_entries[i + 1].get("morph_anchors", []))
        shared = sorted(a_set & b_set)
        if shared:
            morph_pairs.append(
                {
                    "from": i + 1,
                    "to": i + 2,
                    "anchors": shared,
                }
            )

    deck_manifest: dict[str, Any] = {
        "schema_version": "3.2.0",
        "title": deck_meta["title"],
        "subtitle": deck_meta["subtitle"],
        "eyebrow": deck_meta["eyebrow"],
        "footer": deck_meta["footer"],
        "ratio": "16:9",
        "canvas": [CANVAS_WIDTH, CANVAS_HEIGHT],
        "palette": deck_meta["palette"],
        "font_style": font_style,
        "motion": motion,
        "rail_tabs": deck_meta["rail_tabs"],
        "theme": "web/theme.json",
        "slides": slide_entries,
        "morph_pairs": morph_pairs,
    }
    deck_manifest_path.write_text(
        json.dumps(deck_manifest, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )

    return {
        "ok": True,
        "deck": str(out_dir),
        "slides": total,
        "recipes": used_recipes,
        "morph_pairs": morph_pairs,
    }


# ---------------------------------------------------------------------------
# CLI 入口
# ---------------------------------------------------------------------------

def _build_arg_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="scene_recipes.py",
        description="yf-ppt 场景版式配方查询与项目脚手架生成器（纯标准库）",
    )
    parser.add_argument(
        "--list",
        action="store_true",
        help="以 JSON 格式列出全部 8 套内置版式配方",
    )
    parser.add_argument(
        "--plan",
        type=Path,
        help="输入演示计划 JSON 文件路径",
    )
    parser.add_argument(
        "--out",
        type=Path,
        help="输出项目目录路径",
    )
    parser.add_argument(
        "--overwrite",
        action="store_true",
        help="若目标目录已存在 yf-deck.json 则允许覆盖",
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    """命令行主入口。"""
    parser = _build_arg_parser()
    args = parser.parse_args(argv)

    if args.list:
        print(json.dumps(list_recipes(), ensure_ascii=False, indent=2))
        return 0

    if args.plan is not None and args.out is not None:
        if not args.plan.is_file():
            print(
                json.dumps({"ok": False, "error": f"计划文件不存在: {args.plan}"}, ensure_ascii=False),
                file=sys.stderr,
            )
            return 1
        plan_data = json.loads(args.plan.read_text(encoding="utf-8"))
        result = scaffold_deck(args.out, plan_data, overwrite=args.overwrite)
        print(json.dumps(result, ensure_ascii=False, indent=2))
        return 0

    parser.print_help(sys.stderr)
    return 1


if __name__ == "__main__":
    raise SystemExit(main())
