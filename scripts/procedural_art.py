#!/usr/bin/env python3
"""yf-ppt v4.6.0 程序化大师底图与概念主视觉生成器（100% 纯标准库 SVG + 延迟可选 Pillow 2K PNG）。

吸收 Libraries.dev / React Bits / Aceternity UI / Cult UI 高级视觉密码，严守以下底线：
1. 顶层零第三方依赖，SVG 路径 100% 通过 `python -S` 运行，完美兼容 PowerPoint `<asvg:svgBlip>` 双轨矢量；
2. 延迟导入 Pillow 时支持直出 2560x1440 真 2K 超清 PNG；
3. 全套 5 种风格自动绑定 palette.py 20 套非 Tailwind 策展色板，严禁廉价 RGB 霓虹；
4. 严格在指定 `quiet_side`（默认左侧）留出高对比纯净落字区（Quiet-Zone）。
"""

from __future__ import annotations

import argparse
import hashlib
import json
import math
import os
import random
import sys
import tempfile
from pathlib import Path
from typing import Any

SCHEMA_VERSION = "yf-procedural-art/v1"
ART_STYLES: tuple[str, ...] = (
    "thinking-orb",
    "liquid-metal",
    "edge-aurora",
    "precision-grid",
    "clay-totem",
)
VALID_QUIET_SIDES: frozenset[str] = frozenset({"left", "right", "top", "bottom", "none"})
DEFAULT_SVG_SIZE: tuple[int, int] = (1920, 1080)
DEFAULT_PNG_2K_SIZE: tuple[int, int] = (2560, 1440)

# 内置零 Tailwind 兜底色板（当独立 python -S 运行且未加载 motion_kit 时仍 100% 可用）
_BUILTIN_PALETTES: dict[str, dict[str, str]] = {
    "matte-graphite": {
        "name": "matte-graphite",
        "polarity": "dark",
        "bg": "#141414",
        "surface": "#1C1C1F",
        "ink": "#F5F5F7",
        "muted": "#8E8E93",
        "accent": "#C8D1DF",
        "accent2": "#7E8FA6",
    },
    "obsidian-silver": {
        "name": "obsidian-silver",
        "polarity": "dark",
        "bg": "#0E1013",
        "surface": "#16191F",
        "ink": "#F2F3F5",
        "muted": "#8E97A6",
        "accent": "#C8CDD6",
        "accent2": "#B89763",
    },
    "cinema-dusk": {
        "name": "cinema-dusk",
        "polarity": "dark",
        "bg": "#12151C",
        "surface": "#1A1F29",
        "ink": "#ECEAE4",
        "muted": "#969FAD",
        "accent": "#C49A6C",
        "accent2": "#7E94AE",
    },
    "xuan-paper": {
        "name": "xuan-paper",
        "polarity": "light",
        "bg": "#F5F0E6",
        "surface": "#ECE4D5",
        "ink": "#1E1B18",
        "muted": "#665E53",
        "accent": "#A82B24",
        "accent2": "#6F5B3E",
    },
    "apple-mist": {
        "name": "apple-mist",
        "polarity": "light",
        "bg": "#F6F7F9",
        "surface": "#ECEFF3",
        "ink": "#1A1B1E",
        "muted": "#5B6270",
        "accent": "#2C5E9E",
        "accent2": "#7C5C3E",
    },
    "swiss-grid": {
        "name": "swiss-grid",
        "polarity": "light",
        "bg": "#F7F7F5",
        "surface": "#EFEFEB",
        "ink": "#111111",
        "muted": "#5C5C58",
        "accent": "#002FA7",
        "accent2": "#B83B1D",
    },
    "executive-navy": {
        "name": "executive-navy",
        "polarity": "light",
        "bg": "#FAFBFD",
        "surface": "#F0F4F9",
        "ink": "#0F1F38",
        "muted": "#4E6078",
        "accent": "#0B4F8A",
        "accent2": "#B85A1B",
    },
}


def _hex_to_rgb(raw: str, fallback: tuple[int, int, int] = (20, 20, 20)) -> tuple[int, int, int]:
    s = str(raw or "").strip().lstrip("#")
    if len(s) == 3:
        s = "".join(c * 2 for c in s)
    if len(s) != 6:
        return fallback
    try:
        return int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16)
    except ValueError:
        return fallback


def _rgb_to_hex(r: int, g: int, b: int) -> str:
    return f"#{max(0, min(255, int(r))):02X}{max(0, min(255, int(g))):02X}{max(0, min(255, int(b))):02X}"


def _mix_hex(hex_a: str, hex_b: str, t: float) -> str:
    t_c = max(0.0, min(1.0, float(t)))
    ar, ag, ab = _hex_to_rgb(hex_a)
    br, bg, bb = _hex_to_rgb(hex_b)
    return _rgb_to_hex(
        round(ar + (br - ar) * t_c),
        round(ag + (bg - ag) * t_c),
        round(ab + (bb - ab) * t_c),
    )


def _mix_rgb(a: tuple[int, int, int], b: tuple[int, int, int], t: float) -> tuple[int, int, int]:
    t_c = max(0.0, min(1.0, float(t)))
    return (
        max(0, min(255, round(a[0] + (b[0] - a[0]) * t_c))),
        max(0, min(255, round(a[1] + (b[1] - a[1]) * t_c))),
        max(0, min(255, round(a[2] + (b[2] - a[2]) * t_c))),
    )


def _luma(hex_str: str) -> float:
    r, g, b = _hex_to_rgb(hex_str)
    return (0.2126 * r + 0.7152 * g + 0.0722 * b) / 255.0


def _try_load_curated_palette(name: str) -> dict[str, str] | None:
    """尝试从同目录 motion_kit/palette.py 读取 20 套策展色板，零重依赖。"""
    key = name.strip().lower()
    if key in _BUILTIN_PALETTES:
        return dict(_BUILTIN_PALETTES[key])
    scripts_dir = str(Path(__file__).resolve().parent)
    if scripts_dir not in sys.path:
        sys.path.insert(0, scripts_dir)
    try:
        from motion_kit.palette import CURATED_PALETTES  # type: ignore[import-not-found]
        row = CURATED_PALETTES.get(key)
        if isinstance(row, dict):
            bg = str(row.get("bg") or "#141414").upper()
            ink = str(row.get("ink") or "#F5F5F7").upper()
            accent = str(row.get("accent") or "#C8D1DF").upper()
            pol = str(row.get("polarity") or ("dark" if _luma(bg) < 0.45 else "light"))
            surface = _mix_hex(bg, ink, 0.07 if pol == "dark" else 0.05)
            muted = _mix_hex(bg, ink, 0.56)
            accent2 = _mix_hex(accent, ink if pol == "dark" else bg, 0.28)
            return {
                "name": key,
                "polarity": pol,
                "bg": bg,
                "surface": surface,
                "ink": ink,
                "muted": muted,
                "accent": accent,
                "accent2": accent2,
            }
    except Exception:
        pass
    return None


def resolve_art_palette(palette: str | dict[str, Any] | None = None) -> dict[str, str]:
    """解析色板名称或字典为标准视觉令牌，默认 matte-graphite。"""
    if palette is None:
        return dict(_BUILTIN_PALETTES["matte-graphite"])
    if isinstance(palette, str):
        found = _try_load_curated_palette(palette)
        return found if found is not None else dict(_BUILTIN_PALETTES["matte-graphite"])
    if isinstance(palette, dict):
        base = dict(_BUILTIN_PALETTES["matte-graphite"])
        if isinstance(palette.get("name"), str):
            loaded = _try_load_curated_palette(palette["name"])
            if loaded:
                base = loaded
        bg = str(palette.get("bg") or base["bg"]).upper()
        ink = str(palette.get("ink") or palette.get("text") or base["ink"]).upper()
        accent = str(palette.get("accent") or base["accent"]).upper()
        pol = str(palette.get("polarity") or ("dark" if _luma(bg) < 0.45 else "light"))
        surface = str(palette.get("surface") or _mix_hex(bg, ink, 0.07 if pol == "dark" else 0.05)).upper()
        muted = str(palette.get("muted") or palette.get("text_muted") or _mix_hex(bg, ink, 0.56)).upper()
        accent2 = str(palette.get("accent2") or palette.get("accent_secondary") or _mix_hex(accent, ink, 0.25)).upper()
        return {
            "name": str(palette.get("name") or base["name"]),
            "polarity": pol,
            "bg": bg,
            "surface": surface,
            "ink": ink,
            "muted": muted,
            "accent": accent,
            "accent2": accent2,
        }
    return dict(_BUILTIN_PALETTES["matte-graphite"])


def _focal_center(width: int, height: int, quiet_side: str) -> tuple[float, float]:
    """根据安全落字区 quiet_side 计算视觉主体重心，确保落字侧保持高对比纯净留白。"""
    if quiet_side == "left":
        return width * 0.74, height * 0.50
    if quiet_side == "right":
        return width * 0.26, height * 0.50
    if quiet_side == "top":
        return width * 0.50, height * 0.72
    if quiet_side == "bottom":
        return width * 0.50, height * 0.30
    return width * 0.50, height * 0.50


def _id_prefix(style: str, seed: int, pal_name: str) -> str:
    h = hashlib.sha1(f"{style}:{seed}:{pal_name}".encode("utf-8")).hexdigest()[:6]
    return f"yfa_{h}"


# ---------------------------------------------------------------------------
# 5 套大师级纯标准库 SVG 视觉生成器
# ---------------------------------------------------------------------------

def _svg_thinking_orb(w: int, h: int, pal: dict[str, str], seed: int, quiet_side: str) -> str:
    """单色 3D Fibonacci 球面点阵星团（复刻 Libraries.dev Thinking Orbs，严禁彩虹霓虹）。"""
    rng = random.Random(seed)
    pid = _id_prefix("orb", seed, pal["name"])
    cx, cy = _focal_center(w, h, quiet_side)
    radius = min(w, h) * 0.34
    is_dark = pal["polarity"] == "dark"
    dot_hi = pal["ink"]
    dot_mid = _mix_hex(pal["ink"], pal["bg"], 0.38)
    halo_col = _mix_hex(pal["accent"], pal["ink"], 0.45)

    # Fibonacci 球面均匀采样 340 点 + 强 3D 透视景深 + 左上主光衰减（复刻 Libraries.dev 立体感）
    n_pts = 340
    golden_angle = math.pi * (3.0 - math.sqrt(5.0))
    tilt_x = 0.44 + rng.uniform(-0.05, 0.05)
    tilt_y = 0.62 + rng.uniform(-0.08, 0.08)
    cos_x, sin_x = math.cos(tilt_x), math.sin(tilt_x)
    cos_y, sin_y = math.cos(tilt_y), math.sin(tilt_y)

    projected: list[tuple[float, float, float, float]] = []
    for i in range(n_pts):
        y0 = 1.0 - (i / float(n_pts - 1)) * 2.0
        r_slice = math.sqrt(max(0.0, 1.0 - y0 * y0))
        theta = golden_angle * i
        x0 = math.cos(theta) * r_slice
        z0 = math.sin(theta) * r_slice
        # 轻度有机星团起伏，保留球体轮廓清晰
        wobble = 1.0 + 0.04 * math.sin(theta * 3.0 + y0 * 3.5)
        x0 *= wobble
        y0 *= wobble
        z0 *= wobble
        x1 = x0 * cos_y + z0 * sin_y
        z1 = -x0 * sin_y + z0 * cos_y
        y2 = y0 * cos_x - z1 * sin_x
        z2 = y0 * sin_x + z1 * cos_x
        # 更强透视压差 + 左上主光球面明暗，立体感拉满
        persp = 2.15 / (2.15 - z2 * 0.98)
        sx = cx + x1 * radius * persp * 0.92
        sy = cy + y2 * radius * persp * 0.92
        depth = max(0.0, min(1.0, (z2 + 1.08) / 2.16))
        shade = max(0.0, min(1.0, 0.52 + 0.48 * (-0.38 * x1 - 0.44 * y2 + 0.81 * z2)))
        projected.append((depth, sx, sy, shade))

    projected.sort(key=lambda item: item[0])
    dots_xml: list[str] = []
    scale_k = min(w, h) / 1080.0
    for depth, sx, sy, shade in projected:
        r_dot = (0.95 + (depth ** 2.1) * 5.8) * scale_k
        op_base = 0.05 + (depth ** 2.0) * (0.55 + 0.38 * shade)
        op = op_base if is_dark else (op_base * 0.86)
        fill = dot_hi if (depth > 0.56 and shade > 0.48) else dot_mid
        dots_xml.append(f'<circle cx="{sx:.1f}" cy="{sy:.1f}" r="{r_dot:.2f}" fill="{fill}" fill-opacity="{min(0.96, op):.3f}"/>')

    # 外围极细轨道参考环与柔和球心漫反射光晕
    orbit_r1 = radius * 1.18
    orbit_r2 = radius * 1.34
    ring_op = "0.12" if is_dark else "0.15"
    halo_op = "0.20" if is_dark else "0.12"
    return (
        f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {w} {h}" width="{w}" height="{h}" '
        f'data-yf-art-style="thinking-orb" data-yf-quiet-side="{quiet_side}">\n'
        f'  <defs>\n'
        f'    <radialGradient id="{pid}_halo" cx="50%" cy="50%" r="50%">\n'
        f'      <stop offset="0%" stop-color="{halo_col}" stop-opacity="{halo_op}"/>\n'
        f'      <stop offset="58%" stop-color="{halo_col}" stop-opacity="0.04"/>\n'
        f'      <stop offset="100%" stop-color="{pal["bg"]}" stop-opacity="0"/>\n'
        f'    </radialGradient>\n'
        f'  </defs>\n'
        f'  <rect width="{w}" height="{h}" fill="{pal["bg"]}"/>\n'
        f'  <circle cx="{cx:.1f}" cy="{cy:.1f}" r="{radius * 1.65:.1f}" fill="url(#{pid}_halo)"/>\n'
        f'  <circle cx="{cx:.1f}" cy="{cy:.1f}" r="{orbit_r1:.1f}" fill="none" stroke="{pal["ink"]}" stroke-opacity="{ring_op}" stroke-width="1"/>\n'
        f'  <circle cx="{cx:.1f}" cy="{cy:.1f}" r="{orbit_r2:.1f}" fill="none" stroke="{pal["ink"]}" stroke-opacity="0.07" stroke-width="1" stroke-dasharray="4 10"/>\n'
        f'  <g>{"".join(dots_xml)}</g>\n'
        f'</svg>\n'
    )


def _svg_liquid_metal(w: int, h: int, pal: dict[str, str], seed: int, quiet_side: str) -> str:
    """液态镀铬折面丝带（复刻 Libraries.dev Metal / Gallium 冷银镜面质感）。"""
    rng = random.Random(seed)
    pid = _id_prefix("metal", seed, pal["name"])
    is_dark = pal["polarity"] == "dark"
    cx, cy = _focal_center(w, h, quiet_side)

    c_dark = _mix_hex(pal["bg"], pal["ink"], 0.10 if is_dark else 0.72)
    c_mid = _mix_hex(pal["accent"], pal["ink"], 0.35 if is_dark else 0.15)
    c_hi = "#FFFFFF" if is_dark else _mix_hex(pal["bg"], "#FFFFFF", 0.75)
    c_edge = _mix_hex(pal["accent"], pal["bg"], 0.35)

    ribbons: list[str] = []
    phase = rng.uniform(0.0, 2.0)
    span_x = w * 0.56
    base_x = cx - span_x * 0.42 if quiet_side == "left" else (cx - span_x * 0.58)
    for idx in range(7):
        t = idx / 6.0
        y_off = (t - 0.5) * h * 0.62
        amp = h * (0.14 + 0.05 * math.sin(idx * 1.3 + phase))
        thickness = h * (0.085 - 0.006 * abs(idx - 3))
        x0 = base_x - w * 0.05 + idx * w * 0.025
        x3 = x0 + span_x * 1.18
        x1 = x0 + span_x * 0.36
        x2 = x0 + span_x * 0.78
        y0 = cy + y_off - amp * 0.55
        y1 = cy + y_off + amp * 0.85
        y2 = cy + y_off - amp * 0.90
        y3 = cy + y_off + amp * 0.35
        d_path = (
            f"M {x0:.1f} {y0:.1f} "
            f"C {x1:.1f} {y1:.1f}, {x2:.1f} {y2:.1f}, {x3:.1f} {y3:.1f} "
            f"L {x3:.1f} {y3 + thickness:.1f} "
            f"C {x2:.1f} {y2 + thickness * 0.82:.1f}, {x1:.1f} {y1 + thickness * 1.18:.1f}, {x0:.1f} {y0 + thickness * 0.72:.1f} Z"
        )
        op = 0.24 + 0.46 * (1.0 - abs(t - 0.5) * 1.45)
        grad_id = f"{pid}_g{idx % 2}"
        ribbons.append(f'<path d="{d_path}" fill="url(#{grad_id})" fill-opacity="{op:.3f}"/>')
        # 极细 1.2px 镀铬棱线高光
        ridge = f"M {x0:.1f} {y0:.1f} C {x1:.1f} {y1:.1f}, {x2:.1f} {y2:.1f}, {x3:.1f} {y3:.1f}"
        ribbons.append(f'<path d="{ridge}" fill="none" stroke="{c_hi}" stroke-opacity="{op * 0.62:.3f}" stroke-width="1.3"/>')

    # Quiet-Zone 柔顺遮罩确保落字侧绝对纯净
    mask_x1, mask_x2 = ("0%", "58%") if quiet_side == "left" else (("100%", "42%") if quiet_side == "right" else ("0%", "0%"))
    quiet_rect = ""
    if quiet_side in ("left", "right"):
        quiet_rect = (
            f'  <rect width="{w}" height="{h}" fill="url(#{pid}_quiet)"/>\n'
        )
    return (
        f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {w} {h}" width="{w}" height="{h}" '
        f'data-yf-art-style="liquid-metal" data-yf-quiet-side="{quiet_side}">\n'
        f'  <defs>\n'
        f'    <linearGradient id="{pid}_g0" x1="0%" y1="0%" x2="100%" y2="100%">\n'
        f'      <stop offset="0%" stop-color="{c_dark}"/>\n'
        f'      <stop offset="32%" stop-color="{c_mid}"/>\n'
        f'      <stop offset="52%" stop-color="{c_hi}"/>\n'
        f'      <stop offset="74%" stop-color="{c_edge}"/>\n'
        f'      <stop offset="100%" stop-color="{pal["bg"]}"/>\n'
        f'    </linearGradient>\n'
        f'    <linearGradient id="{pid}_g1" x1="15%" y1="100%" x2="88%" y2="0%">\n'
        f'      <stop offset="0%" stop-color="{pal["bg"]}"/>\n'
        f'      <stop offset="28%" stop-color="{c_edge}"/>\n'
        f'      <stop offset="56%" stop-color="{c_hi}"/>\n'
        f'      <stop offset="82%" stop-color="{c_mid}"/>\n'
        f'      <stop offset="100%" stop-color="{c_dark}"/>\n'
        f'    </linearGradient>\n'
        f'    <linearGradient id="{pid}_quiet" x1="{mask_x1}" y1="0%" x2="{mask_x2}" y2="0%">\n'
        f'      <stop offset="0%" stop-color="{pal["bg"]}" stop-opacity="1"/>\n'
        f'      <stop offset="68%" stop-color="{pal["bg"]}" stop-opacity="0.92"/>\n'
        f'      <stop offset="100%" stop-color="{pal["bg"]}" stop-opacity="0"/>\n'
        f'    </linearGradient>\n'
        f'  </defs>\n'
        f'  <rect width="{w}" height="{h}" fill="{pal["bg"]}"/>\n'
        f'  <g>{"".join(ribbons)}</g>\n'
        f'{quiet_rect}'
        f'</svg>\n'
    )


def _svg_edge_aurora(w: int, h: int, pal: dict[str, str], seed: int, quiet_side: str) -> str:
    """底缘/侧缘限域柔光极光（纯径向渐变零滤镜裁切失真，PowerPoint/网页双端高保真呈现）。"""
    rng = random.Random(seed)
    pid = _id_prefix("aurora", seed, pal["name"])
    is_dark = pal["polarity"] == "dark"
    # Apple Voice 级低饱和三色极光：冷银蓝 + 柔和琥珀金 + 雾青（绝不霓虹）
    c1 = _mix_hex(pal["accent"], "#6AA4B8", 0.42)
    c2 = _mix_hex(pal["accent2"], "#C89B6E", 0.46)
    c3 = _mix_hex(pal["accent"], "#9BA8C8", 0.40)
    op1 = "0.42" if is_dark else "0.24"
    op2 = "0.34" if is_dark else "0.20"
    op3 = "0.30" if is_dark else "0.18"

    ey = h * (0.02 if quiet_side == "bottom" else 0.99)
    dx = rng.uniform(-0.03, 0.03) * w
    return (
        f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {w} {h}" width="{w}" height="{h}" '
        f'data-yf-art-style="edge-aurora" data-yf-quiet-side="{quiet_side}">\n'
        f'  <defs>\n'
        f'    <radialGradient id="{pid}_a1" cx="50%" cy="50%" r="50%">\n'
        f'      <stop offset="0%" stop-color="{c1}" stop-opacity="{op1}"/>\n'
        f'      <stop offset="48%" stop-color="{c1}" stop-opacity="0.16"/>\n'
        f'      <stop offset="100%" stop-color="{pal["bg"]}" stop-opacity="0"/>\n'
        f'    </radialGradient>\n'
        f'    <radialGradient id="{pid}_a2" cx="50%" cy="50%" r="50%">\n'
        f'      <stop offset="0%" stop-color="{c2}" stop-opacity="{op2}"/>\n'
        f'      <stop offset="52%" stop-color="{c2}" stop-opacity="0.13"/>\n'
        f'      <stop offset="100%" stop-color="{pal["bg"]}" stop-opacity="0"/>\n'
        f'    </radialGradient>\n'
        f'    <radialGradient id="{pid}_a3" cx="50%" cy="50%" r="50%">\n'
        f'      <stop offset="0%" stop-color="{c3}" stop-opacity="{op3}"/>\n'
        f'      <stop offset="50%" stop-color="{c3}" stop-opacity="0.11"/>\n'
        f'      <stop offset="100%" stop-color="{pal["bg"]}" stop-opacity="0"/>\n'
        f'    </radialGradient>\n'
        f'  </defs>\n'
        f'  <rect width="{w}" height="{h}" fill="{pal["bg"]}"/>\n'
        f'  <ellipse cx="{w * 0.28 + dx:.1f}" cy="{ey:.1f}" rx="{w * 0.36:.1f}" ry="{h * 0.23:.1f}" fill="url(#{pid}_a1)"/>\n'
        f'  <ellipse cx="{w * 0.58 - dx:.1f}" cy="{ey:.1f}" rx="{w * 0.34:.1f}" ry="{h * 0.21:.1f}" fill="url(#{pid}_a2)"/>\n'
        f'  <ellipse cx="{w * 0.82:.1f}" cy="{ey:.1f}" rx="{w * 0.28:.1f}" ry="{h * 0.18:.1f}" fill="url(#{pid}_a3)"/>\n'
        f'</svg>\n'
    )


def _svg_precision_grid(w: int, h: int, pal: dict[str, str], seed: int, quiet_side: str) -> str:
    """极细建筑发丝点阵网格 + 2 道克制主题色窄光束（复刻 Aceternity Grid Beam / React Bits DotGrid）。"""
    rng = random.Random(seed)
    pid = _id_prefix("grid", seed, pal["name"])
    is_dark = pal["polarity"] == "dark"
    cx, cy = _focal_center(w, h, quiet_side)
    step = max(48, round(min(w, h) / 15.0))
    line_op = "0.10" if is_dark else "0.11"
    dot_op = "0.24" if is_dark else "0.22"

    grid_lines: list[str] = []
    for x in range(0, w + 1, step):
        grid_lines.append(f'<line x1="{x}" y1="0" x2="{x}" y2="{h}" stroke="{pal["ink"]}" stroke-opacity="{line_op}" stroke-width="1"/>')
    for y in range(0, h + 1, step):
        grid_lines.append(f'<line x1="0" y1="{y}" x2="{w}" y2="{y}" stroke="{pal["ink"]}" stroke-opacity="{line_op}" stroke-width="1"/>')

    # 在非 quiet_side 侧布置 2 条水平+垂直主题色窄流光束及交点微光锚（quiet_side=="bottom" 时锚定右上留白角防压卡片）
    if quiet_side == "bottom":
        bx = round((w * 0.84) / step) * step
        by = round((h * 0.22) / step) * step
        b_len = round(w * 0.22)
        v_len = round(h * 0.24)
    else:
        bx = round(cx / step) * step
        by = round((cy + rng.uniform(-0.10, 0.10) * h) / step) * step
        b_len = round(w * 0.30)
        v_len = round(h * 0.36)
    return (
        f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {w} {h}" width="{w}" height="{h}" '
        f'data-yf-art-style="precision-grid" data-yf-quiet-side="{quiet_side}">\n'
        f'  <defs>\n'
        f'    <radialGradient id="{pid}_mask_grad" cx="{cx / w * 100:.1f}%" cy="{cy / h * 100:.1f}%" r="58%">\n'
        f'      <stop offset="0%" stop-color="#FFFFFF" stop-opacity="1"/>\n'
        f'      <stop offset="55%" stop-color="#FFFFFF" stop-opacity="0.48"/>\n'
        f'      <stop offset="100%" stop-color="#FFFFFF" stop-opacity="0"/>\n'
        f'    </radialGradient>\n'
        f'    <mask id="{pid}_fade"><rect width="{w}" height="{h}" fill="url(#{pid}_mask_grad)"/></mask>\n'
        f'    <linearGradient id="{pid}_beam_h" x1="0%" y1="0%" x2="100%" y2="0%">\n'
        f'      <stop offset="0%" stop-color="{pal["accent"]}" stop-opacity="0"/>\n'
        f'      <stop offset="55%" stop-color="{pal["accent"]}" stop-opacity="0.88"/>\n'
        f'      <stop offset="100%" stop-color="{pal["ink"]}" stop-opacity="0"/>\n'
        f'    </linearGradient>\n'
        f'    <linearGradient id="{pid}_beam_v" x1="0%" y1="0%" x2="0%" y2="100%">\n'
        f'      <stop offset="0%" stop-color="{pal["accent"]}" stop-opacity="0"/>\n'
        f'      <stop offset="52%" stop-color="{pal["accent"]}" stop-opacity="0.85"/>\n'
        f'      <stop offset="100%" stop-color="{pal["ink"]}" stop-opacity="0"/>\n'
        f'    </linearGradient>\n'
        f'  </defs>\n'
        f'  <rect width="{w}" height="{h}" fill="{pal["bg"]}"/>\n'
        f'  <g mask="url(#{pid}_fade)">{"".join(grid_lines)}</g>\n'
        f'  <line x1="{bx - b_len // 2}" y1="{by}" x2="{bx + b_len // 2}" y2="{by}" stroke="url(#{pid}_beam_h)" stroke-width="2.2"/>\n'
        f'  <line x1="{bx}" y1="{by - v_len // 2}" x2="{bx}" y2="{by + v_len // 2}" stroke="url(#{pid}_beam_v)" stroke-width="2.2"/>\n'
        f'  <circle cx="{bx}" cy="{by}" r="5.5" fill="{pal["accent"]}" fill-opacity="0.92"/>\n'
        f'  <circle cx="{bx}" cy="{by}" r="18" fill="{pal["accent"]}" fill-opacity="{dot_op}"/>\n'
        f'</svg>\n'
    )


def _svg_clay_totem(w: int, h: int, pal: dict[str, str], seed: int, quiet_side: str) -> str:
    """温润漫反射 3D 哑光黏土图腾（统一左上柔光灯箱光源 + 紧贴接触阴影 + 饱满构图）。"""
    _ = random.Random(seed)
    pid = _id_prefix("clay", seed, pal["name"])
    is_dark = pal["polarity"] == "dark"
    cx, cy = _focal_center(w, h, quiet_side)
    # 饱满占比：在独立框内占约 62% 画面，告别空旷悬浮
    u = min(w, h) * 0.34

    # 哑光黏土色阶：柔和漫反射高光（非塑料白点）+ 温润本体 + 底部柔和环境遮蔽
    c_main_hi = _mix_hex(pal["accent"], "#FFFFFF", 0.22 if is_dark else 0.20)
    c_main_mid = _mix_hex(pal["accent"], pal["bg"], 0.08)
    c_main_lo = _mix_hex(pal["accent"], "#0E1520" if is_dark else "#18283E", 0.34)

    c_sub_hi = _mix_hex(pal["accent2"], "#FFFFFF", 0.20 if is_dark else 0.18)
    c_sub_mid = pal["accent2"]
    c_sub_lo = _mix_hex(pal["accent2"], "#1A1410", 0.36)

    c_neu_hi = _mix_hex(pal["surface"], "#FFFFFF", 0.18 if is_dark else 0.46)
    c_neu_mid = _mix_hex(pal["surface"], pal["bg"], 0.15)
    c_neu_lo = _mix_hex(pal["surface"], "#0B0D12" if is_dark else "#6B7482", 0.28)

    base_y = cy + u * 0.72
    return (
        f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {w} {h}" width="{w}" height="{h}" '
        f'data-yf-art-style="clay-totem" data-yf-quiet-side="{quiet_side}">\n'
        f'  <defs>\n'
        f'    <radialGradient id="{pid}_m1" cx="30%" cy="24%" r="78%" fx="28%" fy="22%">\n'
        f'      <stop offset="0%" stop-color="{c_main_hi}"/>\n'
        f'      <stop offset="56%" stop-color="{c_main_mid}"/>\n'
        f'      <stop offset="100%" stop-color="{c_main_lo}"/>\n'
        f'    </radialGradient>\n'
        f'    <radialGradient id="{pid}_m2" cx="28%" cy="22%" r="82%" fx="26%" fy="20%">\n'
        f'      <stop offset="0%" stop-color="{c_sub_hi}"/>\n'
        f'      <stop offset="58%" stop-color="{c_sub_mid}"/>\n'
        f'      <stop offset="100%" stop-color="{c_sub_lo}"/>\n'
        f'    </radialGradient>\n'
        f'    <radialGradient id="{pid}_mn" cx="28%" cy="22%" r="82%" fx="26%" fy="20%">\n'
        f'      <stop offset="0%" stop-color="{c_neu_hi}"/>\n'
        f'      <stop offset="60%" stop-color="{c_neu_mid}"/>\n'
        f'      <stop offset="100%" stop-color="{c_neu_lo}"/>\n'
        f'    </radialGradient>\n'
        f'    <radialGradient id="{pid}_sh_wide" cx="50%" cy="50%" r="50%">\n'
        f'      <stop offset="0%" stop-color="#141820" stop-opacity="{"0.46" if is_dark else "0.18"}"/>\n'
        f'      <stop offset="65%" stop-color="#141820" stop-opacity="{"0.16" if is_dark else "0.06"}"/>\n'
        f'      <stop offset="100%" stop-color="#141820" stop-opacity="0"/>\n'
        f'    </radialGradient>\n'
        f'    <radialGradient id="{pid}_sh_contact" cx="50%" cy="50%" r="50%">\n'
        f'      <stop offset="0%" stop-color="#0E1218" stop-opacity="{"0.62" if is_dark else "0.28"}"/>\n'
        f'      <stop offset="100%" stop-color="#0E1218" stop-opacity="0"/>\n'
        f'    </radialGradient>\n'
        f'  </defs>\n'
        f'  <rect width="{w}" height="{h}" fill="{pal["bg"]}"/>\n'
        f'  <ellipse cx="{cx + u * 0.04:.1f}" cy="{base_y + u * 0.14:.1f}" rx="{u * 1.18:.1f}" ry="{u * 0.24:.1f}" fill="url(#{pid}_sh_wide)"/>\n'
        f'  <ellipse cx="{cx + u * 0.06:.1f}" cy="{base_y + u * 0.03:.1f}" rx="{u * 0.78:.1f}" ry="{u * 0.11:.1f}" fill="url(#{pid}_sh_contact)"/>\n'
        f'  <g>\n'
        f'    <rect x="{cx - u * 0.94:.1f}" y="{cy - u * 0.84:.1f}" width="{u * 1.44:.1f}" height="{u * 1.44:.1f}" rx="{u * 0.40:.1f}" fill="url(#{pid}_mn)" stroke="{pal["ink"]}" stroke-opacity="0.08" stroke-width="1.2"/>\n'
        f'    <circle cx="{cx + u * 0.36:.1f}" cy="{cy - u * 0.28:.1f}" r="{u * 0.62:.1f}" fill="url(#{pid}_m1)"/>\n'
        f'    <rect x="{cx - u * 0.56:.1f}" y="{cy + u * 0.16:.1f}" width="{u * 1.38:.1f}" height="{u * 0.56:.1f}" rx="{u * 0.28:.1f}" fill="url(#{pid}_m2)"/>\n'
        f'    <circle cx="{cx - u * 0.52:.1f}" cy="{cy - u * 0.44:.1f}" r="{u * 0.24:.1f}" fill="url(#{pid}_m1)"/>\n'
        f'  </g>\n'
        f'</svg>\n'
    )


_SVG_BUILDERS = {
    "thinking-orb": _svg_thinking_orb,
    "liquid-metal": _svg_liquid_metal,
    "edge-aurora": _svg_edge_aurora,
    "precision-grid": _svg_precision_grid,
    "clay-totem": _svg_clay_totem,
}


def _validate_params(style: str, width: int, height: int, quiet_side: str) -> tuple[str, int, int, str]:
    st = str(style or "").strip().lower()
    if st not in _SVG_BUILDERS:
        raise ValueError(f"不支持的程序化视觉风格: {style!r}（可选: {', '.join(ART_STYLES)}）")
    if isinstance(width, bool) or isinstance(height, bool) or int(width) < 160 or int(height) < 120:
        raise ValueError(f"画布尺寸非法: {width}x{height}（需 >= 160x120）")
    qs = str(quiet_side or "left").strip().lower()
    if qs not in VALID_QUIET_SIDES:
        raise ValueError(f"不支持的 quiet_side: {quiet_side!r}（可选: {', '.join(sorted(VALID_QUIET_SIDES))}）")
    return st, int(width), int(height), qs


def generate_art_svg(
    style: str,
    *,
    palette: str | dict[str, Any] | None = None,
    width: int = DEFAULT_SVG_SIZE[0],
    height: int = DEFAULT_SVG_SIZE[1],
    seed: int = 42,
    quiet_side: str = "left",
) -> str:
    """100% 纯标准库生成指定风格与色板的独立矢量 SVG 字符串（兼容 python -S）。"""
    st, w, h, qs = _validate_params(style, width, height, quiet_side)
    pal = resolve_art_palette(palette)
    return _SVG_BUILDERS[st](w, h, pal, int(seed), qs)


def _atomic_write_text(path: Path, text: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    normalized = text.replace("\r\n", "\n").replace("\r", "\n")
    tmp_path: Path | None = None
    try:
        with tempfile.NamedTemporaryFile(
            mode="w", encoding="utf-8", newline="\n", dir=str(path.parent),
            prefix=".yf_art_", suffix=".tmp", delete=False,
        ) as fh:
            tmp_path = Path(fh.name)
            fh.write(normalized)
        os.replace(tmp_path, path)
    except Exception:
        if tmp_path is not None and tmp_path.exists():
            try:
                tmp_path.unlink()
            except OSError:
                pass
        raise


def write_art_svg(
    style: str,
    out_path: Path | str,
    *,
    palette: str | dict[str, Any] | None = None,
    width: int = DEFAULT_SVG_SIZE[0],
    height: int = DEFAULT_SVG_SIZE[1],
    seed: int = 42,
    quiet_side: str = "left",
) -> dict[str, Any]:
    """生成并原子写入 SVG 文件，返回结构化回执。"""
    svg = generate_art_svg(style, palette=palette, width=width, height=height, seed=seed, quiet_side=quiet_side)
    target = Path(out_path).resolve()
    _atomic_write_text(target, svg)
    pal = resolve_art_palette(palette)
    return {
        "ok": True,
        "schema": SCHEMA_VERSION,
        "format": "svg",
        "style": style,
        "palette": pal["name"],
        "quiet_side": quiet_side,
        "width": int(width),
        "height": int(height),
        "path": str(target),
        "bytes": target.stat().st_size,
    }


def render_art_png_2k(
    style: str,
    out_path: Path | str,
    *,
    palette: str | dict[str, Any] | None = None,
    width: int = DEFAULT_PNG_2K_SIZE[0],
    height: int = DEFAULT_PNG_2K_SIZE[1],
    seed: int = 42,
    quiet_side: str = "left",
) -> dict[str, Any]:
    """延迟导入 Pillow，程序化绘制真 2K（默认 2560x1440）高保真 PNG 底图并原子落盘。"""
    st, w, h, qs = _validate_params(style, width, height, quiet_side)
    pal = resolve_art_palette(palette)
    try:
        from PIL import Image, ImageDraw, ImageFilter
    except ImportError as exc:
        raise ImportError("render_art_png_2k 需要 Pillow（PIL）；纯标准库环境下请改用 generate_art_svg / write_art_svg。") from exc

    bg_rgb = _hex_to_rgb(pal["bg"])
    ink_rgb = _hex_to_rgb(pal["ink"])
    acc_rgb = _hex_to_rgb(pal["accent"])
    acc2_rgb = _hex_to_rgb(pal["accent2"])
    surf_rgb = _hex_to_rgb(pal["surface"])
    is_dark = pal["polarity"] == "dark"
    rng = random.Random(int(seed))
    cx, cy = _focal_center(w, h, qs)

    canvas = Image.new("RGBA", (w, h), (*bg_rgb, 255))

    if st == "thinking-orb":
        # 立体球体柔光晕 + 哑光体积内核 + 左上主光球冠高光 + 强透视 Lambert 3D 点阵球
        glow = Image.new("RGBA", (w, h), (0, 0, 0, 0))
        gd = ImageDraw.Draw(glow)
        rad = min(w, h) * 0.35
        gd.ellipse(
            (cx - rad * 1.55, cy - rad * 1.55, cx + rad * 1.55, cy + rad * 1.55),
            fill=(*acc_rgb, 48 if is_dark else 26),
        )
        # 哑光球体暗核与左上定向高光
        core_col = _mix_rgb(surf_rgb, acc_rgb, 0.22 if is_dark else 0.14)
        gd.ellipse((cx - rad * 0.98, cy - rad * 0.98, cx + rad * 0.98, cy + rad * 0.98), fill=(*core_col, 130 if is_dark else 72))
        hi_col = (244, 247, 252) if is_dark else (255, 255, 255)
        gd.ellipse(
            (cx - rad * 0.72, cy - rad * 0.78, cx + rad * 0.24, cy + rad * 0.18),
            fill=(*hi_col, 72 if is_dark else 96),
        )
        glow = glow.filter(ImageFilter.GaussianBlur(radius=max(32, round(rad * 0.22))))
        canvas = Image.alpha_composite(canvas, glow)

        ov = Image.new("RGBA", (w, h), (0, 0, 0, 0))
        od = ImageDraw.Draw(ov)
        # 双同心精密轨道与倾斜椭圆轨迹
        od.ellipse((cx - rad * 1.15, cy - rad * 1.15, cx + rad * 1.15, cy + rad * 1.15), outline=(*acc_rgb, 56 if is_dark else 64), width=2)
        od.ellipse((cx - rad * 1.32, cy - rad * 0.62, cx + rad * 1.32, cy + rad * 0.62), outline=(*ink_rgb, 28 if is_dark else 34), width=2)
        n_pts = 560
        ga = math.pi * (3.0 - math.sqrt(5.0))
        tx, ty = 0.42 + rng.uniform(-0.06, 0.06), 0.58 + rng.uniform(-0.08, 0.08)
        cx_, sx_, cy_, sy_ = math.cos(tx), math.sin(tx), math.cos(ty), math.sin(ty)
        # 左上主光源向量用于 3D 球面法线着色
        lx, ly, lz = -0.48, -0.52, 0.71
        pts = []
        for i in range(n_pts):
            y0 = 1.0 - (i / float(n_pts - 1)) * 2.0
            rs = math.sqrt(max(0.0, 1.0 - y0 * y0))
            th = ga * i
            wob = 1.0 + 0.055 * math.sin(th * 3.0 + y0 * 4.0)
            x0, y0, z0 = math.cos(th) * rs * wob, y0 * wob, math.sin(th) * rs * wob
            x1, z1 = x0 * cy_ + z0 * sy_, -x0 * sy_ + z0 * cy_
            y2, z2 = y0 * cx_ - z1 * sx_, y0 * sx_ + z1 * cx_
            p = 2.45 / (2.45 - z2 * 0.92)
            depth = max(0.0, min(1.0, (z2 + 1.12) / 2.24))
            ndotl = max(0.0, x1 * lx + y2 * ly + z2 * lz)
            pts.append((depth, ndotl, cx + x1 * rad * p, cy + y2 * rad * p))
        pts.sort(key=lambda t: t[0])
        # 在前景高亮区域绘制极克制近邻几何连线增强立体拓扑感
        front_pts = [pt for pt in pts if pt[0] > 0.74]
        for idx_a in range(0, len(front_pts), 3):
            da, la, ax_p, ay_p = front_pts[idx_a]
            for idx_b in range(idx_a + 1, min(len(front_pts), idx_a + 18)):
                db, lb, bx_p, by_p = front_pts[idx_b]
                dist2 = (ax_p - bx_p) ** 2 + (ay_p - by_p) ** 2
                if 280.0 < dist2 < (rad * 0.24) ** 2:
                    od.line((ax_p, ay_p, bx_p, by_p), fill=(*acc_rgb, 38 if is_dark else 42), width=1)
        for depth, ndotl, px, py in pts:
            rd = (1.6 + (depth ** 1.65) * 7.6 * (0.75 + 0.45 * ndotl)) * (min(w, h) / 1440.0)
            alpha = int(255 * min(0.98, (0.07 + (depth ** 1.85) * (0.58 + 0.36 * ndotl)) if is_dark else (0.06 + (depth ** 1.7) * 0.76)))
            col = hi_col if (depth > 0.62 and ndotl > 0.42) else (_mix_rgb(acc_rgb, ink_rgb, 0.5) if depth > 0.45 else _mix_rgb(ink_rgb, bg_rgb, 0.52))
            od.ellipse((px - rd, py - rd, px + rd, py + rd), fill=(*col, alpha))
        canvas = Image.alpha_composite(canvas, ov)

    elif st == "liquid-metal":
        # 多频域扭曲液态镀铬折面（在 1/2 分辨率计算再双三次超采样提速且丝滑）
        sw, sh = w // 2, h // 2
        metal = Image.new("RGB", (sw, sh), bg_rgb)
        mpx = metal.load()
        phase = rng.uniform(0.0, 3.14)
        hi_rgb = (248, 250, 255) if is_dark else _mix_rgb(bg_rgb, (255, 255, 255), 0.78)
        mid_rgb = _mix_rgb(acc_rgb, ink_rgb, 0.35 if is_dark else 0.15)
        for y in range(sh):
            ny = y / max(1, sh - 1)
            for x in range(sw):
                nx = x / max(1, sw - 1)
                # quiet_side 柔顺权重
                if qs == "left":
                    mask = max(0.0, min(1.0, (nx - 0.34) / 0.38))
                elif qs == "right":
                    mask = max(0.0, min(1.0, (0.66 - nx) / 0.38))
                else:
                    mask = 0.85
                mask = mask * mask * (3.0 - 2.0 * mask)
                # 底部 16% 柔和淡入哑光底色，保障页脚与页码始终保持高对比
                bottom_fade = 1.0 if ny < 0.80 else max(0.0, (0.95 - ny) / 0.15)
                bottom_fade = bottom_fade * bottom_fade * (3.0 - 2.0 * bottom_fade)
                mask *= bottom_fade
                if mask <= 0.002:
                    continue
                # 域扭曲液态镀铬折面 + 锐利镜面脊线高光（复刻 Libraries.dev Metal / Gallium）
                wx = nx + 0.14 * math.sin(ny * 8.6 + phase)
                wy = ny + 0.12 * math.cos(nx * 7.8 - phase * 0.8)
                v = math.sin(wx * 11.0 + wy * 5.2 + phase) + 0.52 * math.cos(wy * 13.5 - wx * 6.4)
                fold = 0.5 + 0.5 * math.sin(v * 2.8 + wx * 4.2)
                # 锐利金属镜面脊线（高次幂）+ 深铬凹槽反差
                ridge = max(0.0, 1.0 - abs(math.sin(v * 2.1 + wy * 3.6))) ** 4.2
                trough = (1.0 - fold) ** 2.2
                base_col = _mix_rgb(bg_rgb, mid_rgb, (0.12 + 0.52 * fold) * mask)
                base_col = _mix_rgb(base_col, (6, 7, 10) if is_dark else bg_rgb, trough * 0.42 * mask)
                if ridge > 0.01:
                    base_col = _mix_rgb(base_col, hi_rgb, min(0.95, ridge * 0.88 * mask))
                mpx[x, y] = base_col
        metal = metal.resize((w, h), Image.Resampling.BICUBIC)
        canvas = metal.convert("RGBA")

    elif st == "edge-aurora":
        layer = Image.new("RGBA", (w, h), (0, 0, 0, 0))
        ld = ImageDraw.Draw(layer)
        ey = h * (0.04 if qs == "bottom" else 0.96)
        a1 = 108 if is_dark else 66
        a2 = 82 if is_dark else 50
        ld.ellipse((w * -0.02, ey - h * 0.18, w * 0.66, ey + h * 0.18), fill=(*acc_rgb, a1))
        ld.ellipse((w * 0.32, ey - h * 0.17, w * 0.92, ey + h * 0.17), fill=(*acc2_rgb, a2))
        ld.ellipse((w * 0.56, ey - h * 0.15, w * 1.04, ey + h * 0.15), fill=(*_mix_rgb(acc_rgb, ink_rgb, 0.35), a2))
        layer = layer.filter(ImageFilter.GaussianBlur(radius=max(42, round(min(w, h) * 0.06))))
        # 严格裁剪在边缘 30% 内，杜绝漫灌污染文字区
        clip = Image.new("L", (w, h), 0)
        cd = ImageDraw.Draw(clip)
        if qs == "bottom":
            cd.rectangle((0, 0, w, round(h * 0.30)), fill=255)
        else:
            cd.rectangle((0, round(h * 0.70), w, h), fill=255)
        clip = clip.filter(ImageFilter.GaussianBlur(radius=18))
        r_ch, g_ch, b_ch, a_ch = layer.split()
        from PIL import ImageChops
        clipped_a = ImageChops.multiply(a_ch, clip)
        layer = Image.merge("RGBA", (r_ch, g_ch, b_ch, clipped_a))
        canvas = Image.alpha_composite(canvas, layer)

    elif st == "precision-grid":
        grid = Image.new("RGBA", (w, h), (0, 0, 0, 0))
        gd = ImageDraw.Draw(grid)
        step = max(64, round(min(w, h) / 15.0))
        for x in range(0, w + 1, step):
            gd.line([(x, 0), (x, h)], fill=(*ink_rgb, 28), width=1)
        for y in range(0, h + 1, step):
            gd.line([(0, y), (w, y)], fill=(*ink_rgb, 28), width=1)
        # 径向渐隐遮罩
        mask = Image.new("L", (w, h), 0)
        md = ImageDraw.Draw(mask)
        rad = min(w, h) * 0.58
        md.ellipse((cx - rad, cy - rad, cx + rad, cy + rad), fill=220)
        mask = mask.filter(ImageFilter.GaussianBlur(radius=max(48, round(rad * 0.35))))
        from PIL import ImageChops
        r_ch, g_ch, b_ch, a_ch = grid.split()
        grid = Image.merge("RGBA", (r_ch, g_ch, b_ch, ImageChops.multiply(a_ch, mask)))
        canvas = Image.alpha_composite(canvas, grid)

        beams = Image.new("RGBA", (w, h), (0, 0, 0, 0))
        bd = ImageDraw.Draw(beams)
        bx = round(cx / step) * step
        by = round(cy / step) * step
        bd.line([(bx - round(w * 0.16), by), (bx + round(w * 0.16), by)], fill=(*acc_rgb, 210), width=3)
        bd.line([(bx, by - round(h * 0.20)), (bx, by + round(h * 0.20))], fill=(*acc_rgb, 210), width=3)
        bd.ellipse((bx - 8, by - 8, bx + 8, by + 8), fill=(*acc_rgb, 240))
        canvas = Image.alpha_composite(canvas, beams)

    elif st == "clay-totem":
        u = min(w, h) * 0.24
        sh = Image.new("RGBA", (w, h), (0, 0, 0, 0))
        sd = ImageDraw.Draw(sh)
        sd.ellipse((cx - u * 1.15, cy + u * 0.96, cx + u * 1.15, cy + u * 1.40), fill=(0, 0, 0, 105 if is_dark else 38))
        sh = sh.filter(ImageFilter.GaussianBlur(radius=32))
        canvas = Image.alpha_composite(canvas, sh)

        ov = Image.new("RGBA", (w, h), (0, 0, 0, 0))
        od = ImageDraw.Draw(ov)
        od.rounded_rectangle(
            (cx - u * 0.92, cy - u * 0.88, cx + u * 0.50, cy + u * 0.54),
            radius=round(u * 0.40),
            fill=(*_mix_rgb(surf_rgb, ink_rgb, 0.10), 255),
            outline=(*ink_rgb, 42),
            width=2,
        )
        od.ellipse((cx - u * 0.24, cy - u * 0.96, cx + u * 1.00, cy + u * 0.28), fill=(*acc_rgb, 255))
        od.rounded_rectangle(
            (cx - u * 0.56, cy + u * 0.16, cx + u * 0.82, cy + u * 0.72),
            radius=round(u * 0.28),
            fill=(*acc2_rgb, 255),
        )
        # 柔光漫反射高光叠层
        rim = Image.new("RGBA", (w, h), (0, 0, 0, 0))
        rd = ImageDraw.Draw(rim)
        rd.ellipse((cx - u * 0.08, cy - u * 0.84, cx + u * 0.56, cy - u * 0.20), fill=(255, 255, 255, 86))
        rim = rim.filter(ImageFilter.GaussianBlur(radius=36))
        canvas = Image.alpha_composite(canvas, ov)
        canvas = Image.alpha_composite(canvas, rim)

    rgb_out = canvas.convert("RGB")
    target = Path(out_path).resolve()
    target.parent.mkdir(parents=True, exist_ok=True)
    tmp_path: Path | None = None
    try:
        with tempfile.NamedTemporaryFile(
            mode="wb", dir=str(target.parent), prefix=".yf_art_png_", suffix=".tmp", delete=False
        ) as fh:
            tmp_path = Path(fh.name)
            rgb_out.save(fh, format="PNG", optimize=True)
        os.replace(tmp_path, target)
    except Exception:
        if tmp_path is not None and tmp_path.exists():
            try:
                tmp_path.unlink()
            except OSError:
                pass
        raise

    return {
        "ok": True,
        "schema": SCHEMA_VERSION,
        "format": "png",
        "style": st,
        "palette": pal["name"],
        "quiet_side": qs,
        "width": w,
        "height": h,
        "path": str(target),
        "bytes": target.stat().st_size,
    }


def main(argv: list[str] | None = None) -> int:
    if hasattr(sys.stdout, "reconfigure"):
        try:
            sys.stdout.reconfigure(encoding="utf-8")
        except Exception:
            pass
    parser = argparse.ArgumentParser(description="yf-ppt v4.6.0 程序化大师底图与概念主视觉生成器")
    parser.add_argument("--style", choices=ART_STYLES, default=None, help="视觉风格")
    parser.add_argument("--palette", default="matte-graphite", help="策展色板名称（默认 matte-graphite）")
    parser.add_argument("--out", default=None, help="输出 SVG 路径")
    parser.add_argument("--png-2k", dest="png_2k", default=None, help="可选：同步输出 2K (2560x1440) PNG 路径")
    parser.add_argument("--width", type=int, default=DEFAULT_SVG_SIZE[0], help="SVG 宽度（默认 1920）")
    parser.add_argument("--height", type=int, default=DEFAULT_SVG_SIZE[1], help="SVG 高度（默认 1080）")
    parser.add_argument("--seed", type=int, default=42, help="确定性随机种子（默认 42）")
    parser.add_argument("--quiet-side", dest="quiet_side", default="left", choices=sorted(VALID_QUIET_SIDES), help="安全落字留白侧")
    parser.add_argument("--list-styles", action="store_true", help="列出全部支持的程序化视觉风格")
    parser.add_argument("--json", action="store_true", help="以 JSON 输出结果")
    parser.add_argument("--compact", action="store_true", help="以单行紧凑 JSON 输出结果")
    args = parser.parse_args(argv)

    if args.list_styles:
        payload = {"ok": True, "schema": SCHEMA_VERSION, "styles": list(ART_STYLES)}
        print(json.dumps(payload, ensure_ascii=False, separators=(",", ":") if args.compact else None))
        return 0
    if not args.style:
        parser.error("必须指定 --style（或使用 --list-styles 查看全部风格）。")
    if not args.out and not args.png_2k:
        parser.error("至少需要指定 --out <file.svg> 或 --png-2k <file.png> 之一。")

    outputs: dict[str, Any] = {"ok": True, "schema": SCHEMA_VERSION, "style": args.style}
    if args.out:
        outputs["svg"] = write_art_svg(
            args.style, args.out, palette=args.palette,
            width=args.width, height=args.height, seed=args.seed, quiet_side=args.quiet_side,
        )
    if args.png_2k:
        outputs["png_2k"] = render_art_png_2k(
            args.style, args.png_2k, palette=args.palette,
            seed=args.seed, quiet_side=args.quiet_side,
        )

    if args.compact:
        print(json.dumps(outputs, ensure_ascii=False, separators=(",", ":")))
    else:
        print(json.dumps(outputs, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
