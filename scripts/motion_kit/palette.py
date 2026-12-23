"""OKLCH 感知均匀色彩空间与美学设计令牌引擎（融合 yf-aesthetic 第 08-12/15 条，零外部依赖）。"""
from __future__ import annotations

import json
import math
from pathlib import Path
from typing import Any


# 禁用/预警的 Tailwind 高频默认色板与 AI 紫蓝科技风原值
AI_PURPLE_BLUE_HEXES: frozenset[str] = frozenset({
    "4F46E5", "6366F1", "818CF8", "8B5CF6", "A855F7", "9333EA", "7C3AED", "3B82F6", "2563EB", "60A5FA",
})
TAILWIND_BANNED_HEXES: frozenset[str] = frozenset({
    "0F172A", "1E293B", "334155", "475569", "64748B", "94A3B8", "CBD5E1", "E2E8F0", "F1F5F9", "F8FAFC",
    "111827", "1F2937", "374151", "4B5563", "6B7280", "9CA3AF", "D1D5DB", "E5E7EB", "F3F4F6", "F9FAFB",
    "EA580C", "FB923C", "F97316", "C2410C",
}) | AI_PURPLE_BLUE_HEXES

# 21 套非 Tailwind 策展色板预设（覆盖暖/冷/深/浅、中式宣纸、黑银发布会、暗夜电影、瑞士网格、哑光炭灰与五百强深蓝等流派）
CURATED_PALETTES: dict[str, dict[str, str]] = {
    "warm-editorial": {"polarity": "light", "bg": "#F6F2EA", "ink": "#1D1916", "accent": "#B84A27"},
    "ink-studio": {"polarity": "dark", "bg": "#151311", "ink": "#F3EFE7", "accent": "#C67B30"},
    "apple-keynote": {"polarity": "light", "bg": "#F5F5F7", "ink": "#1D1D1F", "accent": "#0062CE"},
    "celadon-craft": {"polarity": "light", "bg": "#F3F5F2", "ink": "#18221D", "accent": "#1F5E51"},
    "cobalt-press": {"polarity": "light", "bg": "#F4F3EF", "ink": "#182130", "accent": "#234B8E"},
    "burgundy-folio": {"polarity": "light", "bg": "#F7F3EE", "ink": "#221A18", "accent": "#8F2636"},
    "obsidian-brass": {"polarity": "dark", "bg": "#13161B", "ink": "#EDEAE4", "accent": "#C88A2E"},
    "swiss-stone": {"polarity": "light", "bg": "#F2F0EB", "ink": "#141413", "accent": "#C93B2B"},
    "ft-salmon": {"polarity": "light", "bg": "#FFF1E5", "ink": "#1F1B18", "accent": "#0D6670"},
    "midnight-sage": {"polarity": "dark", "bg": "#0F1815", "ink": "#F1EFEA", "accent": "#C9A46A"},
    "academic-slate": {"polarity": "light", "bg": "#F1F3F5", "ink": "#16202A", "accent": "#1D4E89"},
    "blueprint-studio": {"polarity": "dark", "bg": "#0E1C26", "ink": "#ECEFEA", "accent": "#D48C46"},
    "museum-umber": {"polarity": "dark", "bg": "#1A1512", "ink": "#F2ECE1", "accent": "#C99A4E"},
    "atelier-silver": {"polarity": "light", "bg": "#ECECE8", "ink": "#191918", "accent": "#A63229"},
    "obsidian-silver": {"polarity": "dark", "bg": "#0E1013", "ink": "#F2F3F5", "accent": "#C8CDD6"},
    "xuan-paper": {"polarity": "light", "bg": "#F5F0E6", "ink": "#1E1B18", "accent": "#A82B24"},
    "apple-mist": {"polarity": "light", "bg": "#F6F7F9", "ink": "#1A1B1E", "accent": "#2C5E9E"},
    "cinema-dusk": {"polarity": "dark", "bg": "#12151C", "ink": "#ECEAE4", "accent": "#C49A6C"},
    "swiss-grid": {"polarity": "light", "bg": "#F7F7F5", "ink": "#111111", "accent": "#002FA7"},
    "matte-graphite": {"polarity": "dark", "bg": "#141414", "ink": "#F5F5F7", "accent": "#C8D1DF"},
    "executive-navy": {"polarity": "light", "bg": "#FAFBFD", "ink": "#0F1F38", "accent": "#0B4F8A"},
}


def wcag_luminance(hex_str: str) -> float:
    """计算 sRGB #RRGGBB 的 WCAG 2.x 相对亮度（0.0 ~ 1.0）。"""
    r, g, b = (c / 255.0 for c in _parse_hex(hex_str))
    return 0.2126 * _srgb_to_lin(r) + 0.7152 * _srgb_to_lin(g) + 0.0722 * _srgb_to_lin(b)


def wcag_contrast(fg_hex: str, bg_hex: str) -> float:
    """计算前景与背景两色之间的精确 WCAG 2.x 对比度（1.0 ~ 21.0）。"""
    la, lb = wcag_luminance(fg_hex), wcag_luminance(bg_hex)
    hi, lo = (la, lb) if la >= lb else (lb, la)
    return (hi + 0.05) / (lo + 0.05)


def ensure_contrast_hex(
    fg_hex: str,
    bg_hex: str,
    min_ratio: float = 4.5,
    *,
    avoid_tailwind: bool = True,
) -> str:
    """保持品牌色相 h 不变，沿 OKLCH 明度 L 双向搜索最小偏移确保对比度 >= min_ratio（兼容中间调背景）。"""
    cur = f"#{_parse_hex(fg_hex)[0]:02X}{_parse_hex(fg_hex)[1]:02X}{_parse_hex(fg_hex)[2]:02X}"
    if wcag_contrast(cur, bg_hex) >= min_ratio and (not avoid_tailwind or cur.lstrip("#") not in TAILWIND_BANNED_HEXES):
        return cur
    L, C, h = hex_to_oklch(cur)
    bg_L = wcag_luminance(bg_hex)
    # 浅底优先压暗、深底优先提亮；主方向不达标时再尝试反方向，避免中间调背景漏解
    primary_dir = -1.0 if bg_L > 0.35 else 1.0
    best_hex = cur
    best_ratio = wcag_contrast(cur, bg_hex)
    best_clean_hex: str | None = None
    best_clean_ratio = -1.0

    for direction in (primary_dir, -primary_dir):
        for step in range(1, 62):
            cand_L = max(0.04, min(0.98, L + direction * step * 0.015))
            cand_C = C * (1.0 - max(0.0, (step - 18) * 0.018))
            cand = oklch_to_hex(cand_L, max(0.0, cand_C), h)
            r = wcag_contrast(cand, bg_hex)
            is_clean = (not avoid_tailwind) or (cand.lstrip("#") not in TAILWIND_BANNED_HEXES)
            if r > best_ratio:
                best_ratio = r
                best_hex = cand
            if is_clean and r > best_clean_ratio:
                best_clean_ratio = r
                best_clean_hex = cand
            if r >= min_ratio and is_clean:
                return cand
    return best_clean_hex if best_clean_hex is not None else best_hex


def detect_tailwind_hexes(hex_values: list[str] | set[str]) -> list[str]:
    """返回颜色集合中命中的 Tailwind 默认原值清单（大写 6 位十六进制）。"""
    hits = {str(v or "").strip().lstrip("#").upper() for v in hex_values} & TAILWIND_BANNED_HEXES
    return sorted(hits)


def _parse_hex(raw: str, fallback: str = "B84A27") -> tuple[int, int, int]:
    s = (raw or "").strip().lstrip("#")
    if len(s) == 3:
        s = "".join(c * 2 for c in s)
    if len(s) != 6:
        s = fallback.lstrip("#")
    try:
        return int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16)
    except ValueError:
        fb = fallback.lstrip("#")
        return int(fb[0:2], 16), int(fb[2:4], 16), int(fb[4:6], 16)


def _srgb_to_lin(v: float) -> float:
    return v / 12.92 if v <= 0.04045 else ((v + 0.055) / 1.055) ** 2.4


def _lin_to_srgb(v: float) -> float:
    v = max(0.0, min(1.0, v))
    return 12.92 * v if v <= 0.0031308 else 1.055 * (v ** (1.0 / 2.4)) - 0.055


def hex_to_oklch(hex_str: str) -> tuple[float, float, float]:
    """将 #RRGGBB 精确转换为 OKLCH (L∈[0,1], C>=0, h∈[0,360))。"""
    r, g, b = (c / 255.0 for c in _parse_hex(hex_str))
    lr, lg, lb = _srgb_to_lin(r), _srgb_to_lin(g), _srgb_to_lin(b)
    l_ = math.cbrt(0.4122214708 * lr + 0.5363325363 * lg + 0.0514459929 * lb)
    m_ = math.cbrt(0.2119034982 * lr + 0.6806995451 * lg + 0.1073969566 * lb)
    s_ = math.cbrt(0.0883024619 * lr + 0.2817188376 * lg + 0.6299787005 * lb)
    L = 0.2104542553 * l_ + 0.7936177850 * m_ - 0.0040720468 * s_
    a = 1.9779984951 * l_ - 2.4285922050 * m_ + 0.4505937099 * s_
    b_ = 0.0259040371 * l_ + 0.7827717662 * m_ - 0.8086757660 * s_
    C = math.hypot(a, b_)
    h = (math.degrees(math.atan2(b_, a)) + 360.0) % 360.0
    return L, C, h


def _oklch_to_linear_rgb(L: float, C: float, h_deg: float) -> tuple[float, float, float]:
    hr = math.radians(h_deg)
    a, b = C * math.cos(hr), C * math.sin(hr)
    l_ = L + 0.3963377774 * a + 0.2158037573 * b
    m_ = L - 0.1055613458 * a - 0.0638541728 * b
    s_ = L - 0.0894841775 * a - 1.2914855480 * b
    l3, m3, s3 = l_ ** 3, m_ ** 3, s_ ** 3
    lr = +4.0767416621 * l3 - 3.3077115913 * m3 + 0.2309699292 * s3
    lg = -1.2684380046 * l3 + 2.6097574011 * m3 - 0.3413193965 * s3
    lb = -0.0041960863 * l3 - 0.7034186147 * m3 + 1.7076147010 * s3
    return lr, lg, lb


def oklch_to_hex(L: float, C: float, h_deg: float) -> str:
    """将 OKLCH 映射回合法 sRGB #RRGGBB（保持感知亮度 L 与色相 h，超出 sRGB 色域时二分收缩彩度 C）。"""
    L = max(0.0, min(1.0, float(L)))
    C = max(0.0, float(C))

    def in_gamut(c_val: float) -> bool:
        lr, lg, lb = _oklch_to_linear_rgb(L, c_val, h_deg)
        return -1e-4 <= lr <= 1.0001 and -1e-4 <= lg <= 1.0001 and -1e-4 <= lb <= 1.0001

    if not in_gamut(C):
        lo, hi = 0.0, C
        for _ in range(18):
            mid = (lo + hi) * 0.5
            if in_gamut(mid):
                lo = mid
            else:
                hi = mid
        C = lo
    lr, lg, lb = _oklch_to_linear_rgb(L, C, h_deg)
    r, g, b = (round(_lin_to_srgb(v) * 255) for v in (lr, lg, lb))
    return f"#{r:02X}{g:02X}{b:02X}"


def build_aesthetic_palette(
    accent_hex: str = "#B84A27",
    polarity: str = "dark",
    bg_hex: str | None = None,
) -> dict[str, Any]:
    """基于 OKLCH 自动生成品牌十级色阶、品牌微染中性灰、深浅三级表面、语义令牌与环境染色阴影色。"""
    aL, aC, ah = hex_to_oklch(accent_hex)
    base_c = max(0.06, min(0.24, aC))
    # 50..900 感知亮度校准阶梯（两端柔降彩度防止荧光过曝或暗部发泥）
    accent_stops = {
        "50": (0.97, base_c * 0.14),
        "100": (0.93, base_c * 0.28),
        "200": (0.86, base_c * 0.50),
        "300": (0.77, base_c * 0.74),
        "400": (0.69, base_c * 0.92),
        "500": (max(0.54, min(0.66, aL)), base_c),
        "600": (0.52, base_c * 0.96),
        "700": (0.43, base_c * 0.84),
        "800": (0.35, base_c * 0.68),
        "900": (0.27, base_c * 0.52),
    }
    accent_scale = {k: oklch_to_hex(L, C, ah) for k, (L, C) in accent_stops.items()}

    # 中性灰倾向：若提供了显式底色则保留底色极性与彩度特征，低彩度中性底色压低微染系数防偏色
    nh = ah
    chroma_scale = 1.0
    norm_bg: str | None = None
    bgL, bgC = 0.0, 0.0
    if bg_hex:
        br, bg_g, bb = _parse_hex(bg_hex)
        norm_bg = f"#{br:02X}{bg_g:02X}{bb:02X}"
        bgL, bgC, bgh = hex_to_oklch(norm_bg)
        if bgC >= 0.012:
            nh = bgh
        else:
            # 低彩度底色（如 apple-keynote #F5F5F7）抑制品牌染色，保持冷静中性
            chroma_scale = max(0.15, bgC / 0.012)
            if bgC >= 0.003:
                nh = bgh
    # 严格控制微染彩度 <= 0.013，形成克制高级的冷/暖灰倾向而非脏灰
    neutral_stops = {
        "50": (0.978, 0.004 * chroma_scale),
        "100": (0.950, 0.006 * chroma_scale),
        "200": (0.895, 0.008 * chroma_scale),
        "300": (0.820, 0.010 * chroma_scale),
        "400": (0.700, 0.011 * chroma_scale),
        "500": (0.560, 0.011 * chroma_scale),
        "600": (0.440, 0.011 * chroma_scale),
        "700": (0.340, 0.012 * chroma_scale),
        "800": (0.255, 0.012 * chroma_scale),
        "900": (0.195, 0.012 * chroma_scale),
        "950": (0.145, 0.011 * chroma_scale),
    }
    neutral_scale = {k: oklch_to_hex(L, C, nh) for k, (L, C) in neutral_stops.items()}

    is_dark = str(polarity or "dark").strip().lower() == "dark"
    base_accent = f"#{_parse_hex(accent_hex)[0]:02X}{_parse_hex(accent_hex)[1]:02X}{_parse_hex(accent_hex)[2]:02X}"
    if is_dark:
        # 深色模式：保留显式深底作为 surface_1 并逐级递增明度，拒绝纯黑 #000
        if norm_bg and bgL < 0.45:
            s2_L = min(0.32, max(bgL + 0.055, 0.195))
            s3_L = min(0.40, max(s2_L + 0.060, 0.255))
            s2_c = max(bgC * 0.9, 0.011 * chroma_scale)
            surfaces = {
                "surface_1": norm_bg,
                "surface_2": oklch_to_hex(s2_L, min(0.018, s2_c), nh),
                "surface_3": oklch_to_hex(s3_L, min(0.020, s2_c), nh),
            }
        else:
            surfaces = {
                "surface_1": neutral_scale["950"],
                "surface_2": neutral_scale["900"],
                "surface_3": neutral_scale["800"],
            }
        s1, s2 = surfaces["surface_1"], surfaces["surface_2"]
        accent_fill = ensure_contrast_hex(base_accent, "#FFFFFF", 4.5)
        accent_text = ensure_contrast_hex(accent_scale["400"], s2, 4.5)
        semantic = {
            "text_primary": ensure_contrast_hex(neutral_scale["50"], s2, 7.0),
            "text_secondary": ensure_contrast_hex(neutral_scale["300"], s2, 5.0),
            "text_muted": ensure_contrast_hex(neutral_scale["400"], s2, 4.5),
            "border_subtle": neutral_scale["800"],
            "border_strong": neutral_scale["700"],
            "accent_fill": accent_fill,
            "accent_text": accent_text,
            "accent_fg": accent_text,
            "accent_soft": oklch_to_hex(0.28, base_c * 0.42, ah),
            "gridline": neutral_scale["700"],
            "status_ok": ensure_contrast_hex("#34D399", s2, 4.5),
            "status_warn": ensure_contrast_hex("#FBBF24", s2, 4.5),
            "status_err": ensure_contrast_hex("#F87171", s2, 4.5),
        }
        ref_bg = s2
    else:
        if norm_bg and bgL >= 0.55:
            s3_L = max(0.86, min(bgL - 0.030, 0.955))
            surfaces = {
                "surface_1": norm_bg,
                "surface_2": "#FFFFFF",
                "surface_3": oklch_to_hex(s3_L, min(0.012, max(bgC * 0.85, 0.006 * chroma_scale)), nh),
            }
        else:
            surfaces = {
                "surface_1": neutral_scale["50"],
                "surface_2": "#FFFFFF",
                "surface_3": neutral_scale["100"],
            }
        s1, s2 = surfaces["surface_1"], surfaces["surface_2"]
        accent_fill = ensure_contrast_hex(base_accent, "#FFFFFF", 4.5)
        # 浅底高亮文字同时保证在主背景 surface_1 与纯白面板 surface_2 上均 >= 4.5:1
        accent_text = ensure_contrast_hex(accent_scale["600"], s1, 4.5)
        if wcag_contrast(accent_text, s2) < 4.5:
            accent_text = ensure_contrast_hex(accent_text, s2, 4.5)
        semantic = {
            "text_primary": ensure_contrast_hex(neutral_scale["950"], s1, 7.0),
            "text_secondary": ensure_contrast_hex(neutral_scale["700"], s1, 5.0),
            "text_muted": ensure_contrast_hex(neutral_scale["500"], s1, 4.5),
            "border_subtle": neutral_scale["200"],
            "border_strong": neutral_scale["300"],
            "accent_fill": accent_fill,
            "accent_text": accent_text,
            "accent_fg": accent_text,
            "accent_soft": accent_scale["50"],
            "gridline": neutral_scale["200"],
            "status_ok": ensure_contrast_hex("#047857", s1, 4.5),
            "status_warn": ensure_contrast_hex("#B45309", s1, 4.5),
            "status_err": ensure_contrast_hex("#B91C1C", s1, 4.5),
        }
        ref_bg = s1

    # 环境染色阴影色：沿用中性底色相 nh，明度 L=0.14 伴克制彩度，绝非纯黑 000000
    shadow_tint = oklch_to_hex(0.14, max(0.008, 0.028 * chroma_scale), nh)
    # 出版级多系列数据可视化色板：主色聚焦 + 低饱和退后灰 + 跨色相且明度分层和谐辅助色（兼顾灰度投影区分）
    muted_series = ensure_contrast_hex(
        oklch_to_hex(0.65 if is_dark else 0.56, 0.014 * chroma_scale, nh),
        ref_bg,
        3.0,
    )
    aux_c = max(0.08, min(0.14, base_c * 0.78))
    aux_specs = (
        ((0.76, aux_c, (ah + 145.0) % 360.0), (0.68, aux_c * 0.92, (ah + 225.0) % 360.0),
         (0.83, aux_c * 0.85, (ah + 55.0) % 360.0), (0.61, aux_c * 0.88, (ah + 295.0) % 360.0))
        if is_dark
        else ((0.47, aux_c, (ah + 145.0) % 360.0), (0.60, aux_c * 0.90, (ah + 225.0) % 360.0),
              (0.52, aux_c * 0.85, (ah + 55.0) % 360.0), (0.39, aux_c * 0.88, (ah + 295.0) % 360.0))
    )
    chart_series = [
        semantic["accent_text"],
        muted_series,
        *[ensure_contrast_hex(oklch_to_hex(lv, cv, hv), ref_bg, 3.0) for lv, cv, hv in aux_specs],
    ]
    contrast_report = {
        "text_primary": round(wcag_contrast(semantic["text_primary"], ref_bg), 2),
        "text_secondary": round(wcag_contrast(semantic["text_secondary"], ref_bg), 2),
        "text_muted": round(wcag_contrast(semantic["text_muted"], ref_bg), 2),
        "accent_text": round(wcag_contrast(semantic["accent_text"], ref_bg), 2),
        "white_on_accent_fill": round(wcag_contrast("#FFFFFF", semantic["accent_fill"]), 2),
        "status_ok": round(wcag_contrast(semantic["status_ok"], ref_bg), 2),
        "status_warn": round(wcag_contrast(semantic["status_warn"], ref_bg), 2),
        "status_err": round(wcag_contrast(semantic["status_err"], ref_bg), 2),
    }

    return {
        "polarity": "dark" if is_dark else "light",
        "accent": base_accent,
        "hue_accent": round(ah, 1),
        "hue_neutral": round(nh, 1),
        "accent_scale": accent_scale,
        "neutral_scale": neutral_scale,
        "surfaces": surfaces,
        "semantic": semantic,
        "contrast_report": contrast_report,
        "shadow_tint": shadow_tint,
        "chart_gridline": semantic["gridline"],
        "chart_ink": semantic["text_primary"],
        "muted_series": muted_series,
        "chart_series": chart_series,
    }


def palette_to_css_vars(palette: dict[str, Any]) -> str:
    """将 OKLCH 调色板渲染为可直插 :root 的 CSS 变量清单。"""
    lines: list[str] = ["      /* OKLCH 品牌十级色阶 + 微染中性灰 + 语义令牌 + 出版图表色阶 */"]
    for k, v in palette["accent_scale"].items():
        lines.append(f"      --accent-{k}: {v};")
    for k, v in palette["neutral_scale"].items():
        lines.append(f"      --neutral-{k}: {v};")
    for k, v in palette["surfaces"].items():
        lines.append(f"      --{k.replace('_', '-')}: {v};")
    for k, v in palette["semantic"].items():
        lines.append(f"      --{k.replace('_', '-')}: {v};")
    for idx, v in enumerate(palette.get("chart_series") or (), start=1):
        lines.append(f"      --chart-{idx}: {v};")
    if palette.get("muted_series"):
        lines.append(f"      --chart-muted: {palette['muted_series']};")
    lines.append(f"      --shadow-tint: {palette['shadow_tint']};")
    return "\n".join(lines)


def _nudge_non_tailwind(
    hex_str: str,
    *,
    ref_bg: str | None = None,
    min_ratio: float = 0.0,
) -> str:
    """避开 Tailwind 禁用原值与 AI 紫蓝默认色；若提供 ref_bg 与 min_ratio 则确保微调后不跌破 WCAG 对比度。"""
    r, g, b = _parse_hex(hex_str)
    clean = f"{r:02X}{g:02X}{b:02X}"
    cur = f"#{clean}"
    if clean not in TAILWIND_BANNED_HEXES:
        return cur
    L, C, h = hex_to_oklch(clean)
    # 浅底优先压暗以增对比度，深底优先提亮以增对比度
    prefer_dark = (wcag_luminance(ref_bg) > 0.35) if ref_bg else False
    deltas = (
        ((-0.015, -5.0), (-0.025, -9.0), (-0.040, 6.0), (0.015, 5.0), (0.025, 9.0))
        if prefer_dark
        else ((0.015, 5.0), (0.025, 9.0), (0.040, -6.0), (-0.015, -5.0), (-0.025, -9.0))
    )
    fallback_clean: str | None = None
    for dL, dh in deltas:
        cand = oklch_to_hex(max(0.05, min(0.96, L + dL)), C, (h + dh) % 360.0)
        if cand.lstrip("#").upper() in TAILWIND_BANNED_HEXES:
            continue
        if fallback_clean is None:
            fallback_clean = cand
        if not ref_bg or min_ratio <= 0.0 or wcag_contrast(cand, ref_bg) >= min_ratio:
            return cand
    if ref_bg and min_ratio > 0.0:
        return ensure_contrast_hex(fallback_clean or cur, ref_bg, min_ratio, avoid_tailwind=True)
    return fallback_clean or oklch_to_hex(max(0.08, min(0.94, L + 0.032)), max(0.01, C * 0.90), (h + 13.0) % 360.0)


def _hue_distance(h1: float, h2: float) -> float:
    diff = abs(h1 - h2) % 360.0
    return min(diff, 360.0 - diff)


def synthesize_oklch_theme(
    seed_hex: str,
    *,
    polarity: str = "auto",
    bg_hex: str | None = None,
    colorblind_safe: bool = True,
) -> dict[str, Any]:
    """从单枚品牌/校徽/参考色一键合成零 Tailwind、色盲友好且双向 WCAG 达标的完整 OKLCH 设计系统。"""
    sr, sg, sb = _parse_hex(seed_hex, "B84A27")
    seed_norm = f"#{sr:02X}{sg:02X}{sb:02X}"
    sL, sC, sh = hex_to_oklch(seed_norm)
    if sC < 0.025:
        seed_tuned = "#C67B30" if str(polarity).lower() == "dark" else "#B84A27"
    else:
        clamped_c = max(0.08, min(0.21, sC))
        clamped_l = max(0.42, min(0.68, sL))
        seed_tuned = oklch_to_hex(clamped_l, clamped_c, sh)
    seed_clean = _nudge_non_tailwind(seed_tuned)

    pol_raw = str(polarity or "auto").strip().lower()
    if pol_raw not in ("light", "dark"):
        if bg_hex:
            pol_resolved = "dark" if wcag_luminance(bg_hex) < 0.25 else "light"
        else:
            pol_resolved = "light"
    else:
        pol_resolved = pol_raw

    bg_clean: str | None = None
    if bg_hex:
        bg_clean = _nudge_non_tailwind(bg_hex)
    else:
        _, _, ch = hex_to_oklch(seed_clean)
        bg_clean = _nudge_non_tailwind(
            oklch_to_hex(0.155, 0.012, ch) if pol_resolved == "dark" else oklch_to_hex(0.962, 0.008, ch)
        )

    pal = build_aesthetic_palette(accent_hex=seed_clean, polarity=pol_resolved, bg_hex=bg_clean)
    for key in ("surface_1", "surface_2", "surface_3"):
        if key in pal["surfaces"]:
            pal["surfaces"][key] = _nudge_non_tailwind(pal["surfaces"][key])
    ref_bg = pal["surfaces"]["surface_2"] if pol_resolved == "dark" else pal["surfaces"]["surface_1"]

    # 对语义色与线条执行保对比度的 Tailwind 洁净校验
    min_ratios = {
        "text_primary": 7.0,
        "text_secondary": 5.0,
        "text_muted": 4.5,
        "accent_text": 4.5,
        "accent_fg": 4.5,
        "status_ok": 4.5,
        "status_warn": 4.5,
        "status_err": 4.5,
    }
    for key, mr in min_ratios.items():
        if key in pal["semantic"]:
            pal["semantic"][key] = ensure_contrast_hex(
                _nudge_non_tailwind(pal["semantic"][key], ref_bg=ref_bg, min_ratio=mr),
                ref_bg,
                mr,
                avoid_tailwind=True,
            )
    pal["semantic"]["accent_fill"] = ensure_contrast_hex(
        _nudge_non_tailwind(pal["semantic"]["accent_fill"], ref_bg="#FFFFFF", min_ratio=4.5),
        "#FFFFFF",
        4.5,
        avoid_tailwind=True,
    )
    for key in ("border_subtle", "border_strong", "gridline"):
        if key in pal["semantic"]:
            pal["semantic"][key] = _nudge_non_tailwind(pal["semantic"][key])
    pal["shadow_tint"] = _nudge_non_tailwind(pal["shadow_tint"])
    pal["chart_gridline"] = pal["semantic"]["gridline"]
    pal["chart_ink"] = pal["semantic"]["text_primary"]
    pal["muted_series"] = ensure_contrast_hex(
        _nudge_non_tailwind(pal["muted_series"], ref_bg=ref_bg, min_ratio=3.0),
        ref_bg,
        3.0,
        avoid_tailwind=True,
    )

    if colorblind_safe:
        # 基于 Okabe-Ito 感知友好色相锚点，自动跳过与主强调色相距 <30° 的冲突锚点，防同色系撞色
        is_dark = pol_resolved == "dark"
        _, _, accent_h = hex_to_oklch(pal["semantic"]["accent_text"])
        candidate_anchors = [
            (248.0, 0.72 if is_dark else 0.44, 0.13),
            (58.0, 0.78 if is_dark else 0.56, 0.14),
            (172.0, 0.76 if is_dark else 0.48, 0.12),
            (332.0, 0.68 if is_dark else 0.46, 0.13),
            ((accent_h + 155.0) % 360.0, 0.74 if is_dark else 0.45, 0.13),
            ((accent_h + 230.0) % 360.0, 0.66 if is_dark else 0.50, 0.12),
        ]
        chosen_hues: list[float] = [accent_h]
        cb_series: list[str] = [
            pal["semantic"]["accent_text"],
            pal["muted_series"],
        ]
        for hue_deg, lum, chroma in candidate_anchors:
            if len(cb_series) >= 6:
                break
            if any(_hue_distance(hue_deg, used) < 30.0 for used in chosen_hues):
                continue
            cand = ensure_contrast_hex(oklch_to_hex(lum, chroma, hue_deg), ref_bg, 3.0, avoid_tailwind=True)
            cand = _nudge_non_tailwind(cand, ref_bg=ref_bg, min_ratio=3.0)
            if cand not in cb_series:
                cb_series.append(cand)
                chosen_hues.append(hue_deg)
        pal["chart_series"] = cb_series

    # 全部微调完成后重算真实 contrast_report，保证报告与色值 100% 一致
    pal["contrast_report"] = {
        "text_primary": round(wcag_contrast(pal["semantic"]["text_primary"], ref_bg), 2),
        "text_secondary": round(wcag_contrast(pal["semantic"]["text_secondary"], ref_bg), 2),
        "text_muted": round(wcag_contrast(pal["semantic"]["text_muted"], ref_bg), 2),
        "accent_text": round(wcag_contrast(pal["semantic"]["accent_text"], ref_bg), 2),
        "white_on_accent_fill": round(wcag_contrast("#FFFFFF", pal["semantic"]["accent_fill"]), 2),
        "status_ok": round(wcag_contrast(pal["semantic"]["status_ok"], ref_bg), 2),
        "status_warn": round(wcag_contrast(pal["semantic"]["status_warn"], ref_bg), 2),
        "status_err": round(wcag_contrast(pal["semantic"]["status_err"], ref_bg), 2),
    }

    all_hexes = (
        list(pal["surfaces"].values())
        + list(pal["semantic"].values())
        + list(pal["chart_series"])
        + [pal["shadow_tint"]]
    )
    pal["seed_hex"] = seed_norm
    pal["colorblind_safe"] = bool(colorblind_safe)
    pal["tailwind_clean"] = len(detect_tailwind_hexes(all_hexes)) == 0
    return pal


def load_deck_palette(deck_dir: Path | None) -> dict[str, Any]:
    """从项目 web/theme.json（若存在）自动推导 OKLCH 调色板与主题元数据（保留显式 chart_series 与预设）。"""
    theme: dict[str, Any] = {}
    if deck_dir is not None:
        tpath = Path(deck_dir) / "web" / "theme.json"
        if tpath.is_file():
            try:
                theme = json.loads(tpath.read_text(encoding="utf-8"))
            except (OSError, ValueError):
                theme = {}
    preset_name = str(theme.get("palette") or "").strip().lower()
    preset = CURATED_PALETTES.get(preset_name, {})
    accent = str(theme.get("accent") or preset.get("accent") or "#B84A27")
    polarity = str(theme.get("polarity") or preset.get("polarity") or "dark")
    bg_hex = str(theme.get("bg") or preset.get("bg") or "") or None
    pal = build_aesthetic_palette(accent_hex=accent, polarity=polarity, bg_hex=bg_hex)
    # 尊重 web/theme.json 中由 extract_palette / synthesize_oklch_theme 写入的定制 chart_series 与 accent_text
    raw_series = theme.get("chart_series")
    if isinstance(raw_series, list) and len(raw_series) >= 6:
        clean_series = [f"#{_parse_hex(str(c))[0]:02X}{_parse_hex(str(c))[1]:02X}{_parse_hex(str(c))[2]:02X}" for c in raw_series[:6]]
        pal["chart_series"] = clean_series
    if isinstance(theme.get("accent_text"), str) and theme["accent_text"].strip().startswith("#"):
        pal["semantic"]["accent_text"] = theme["accent_text"].strip().upper()
        pal["semantic"]["accent_fg"] = pal["semantic"]["accent_text"]
    pal["font_style"] = str(theme.get("font_style") or "editorial-tech")
    pal["preset"] = preset_name or None
    return pal
