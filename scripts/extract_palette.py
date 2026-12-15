"""从参考图（海报/官网/PPT 截图）或单枚品牌色自动提取视觉 DNA 调色板并生成零 Tailwind 的 web/theme.json。"""
from __future__ import annotations

import argparse
import json
from pathlib import Path
import re
import sys
from typing import Any

_SCRIPTS_DIR = str(Path(__file__).resolve().parent)
if _SCRIPTS_DIR not in sys.path:
    sys.path.insert(0, _SCRIPTS_DIR)

from motion_kit.palette import (
    _nudge_non_tailwind,
    hex_to_oklch,
    oklch_to_hex,
    synthesize_oklch_theme,
)

_STRICT_HEX_RE = re.compile(r"^#?(?:[0-9A-Fa-f]{3}|[0-9A-Fa-f]{6})$")


def extract_visual_dna(
    image_path: Path,
    *,
    title: str | None = None,
    font_style: str = "editorial-tech",
    polarity_override: str = "auto",
) -> dict[str, Any]:
    """量化采样参考图，提取主导背景极性、定制底色、品牌主色与完整 OKLCH 令牌（兼容透明底 PNG）。"""
    from PIL import Image

    with Image.open(image_path) as raw:
        # 若含透明通道，先合成到浅暖纸底，避免 RGBA(0,0,0,0) 被直接 .convert("RGB") 误读为纯黑底
        if raw.mode in ("RGBA", "LA") or (raw.mode == "P" and "transparency" in raw.info):
            rgba = raw.convert("RGBA")
            canvas = Image.new("RGBA", rgba.size, (246, 242, 234, 255))
            rgb = Image.alpha_composite(canvas, rgba).convert("RGB")
        else:
            rgb = raw.convert("RGB")
        rgb.thumbnail((160, 160), Image.Resampling.BILINEAR)
        quant = rgb.quantize(colors=12, method=Image.Quantize.MEDIANCUT)
        pal_raw = quant.getpalette() or []
        hist = quant.histogram()

    clusters: list[tuple[int, str, float, float, float]] = []
    total_px = sum(hist[:12]) or 1
    for idx in range(12):
        cnt = hist[idx]
        if cnt <= 0:
            continue
        r, g, b = pal_raw[idx * 3 : idx * 3 + 3]
        hx = f"#{r:02X}{g:02X}{b:02X}"
        L, C, h = hex_to_oklch(hx)
        clusters.append((cnt, hx, L, C, h))
    clusters.sort(key=lambda item: -item[0])
    if not clusters:
        raise ValueError(f"无法从参考图提取颜色：{image_path}")

    bg_candidates = [c for c in clusters if c[3] <= 0.09] or clusters
    _, _raw_bg, bg_L, bg_C, bg_h = bg_candidates[0]
    pol_ov = str(polarity_override or "auto").strip().lower()
    polarity = pol_ov if pol_ov in ("dark", "light") else ("dark" if bg_L < 0.52 else "light")
    if polarity == "dark":
        tuned_bg = oklch_to_hex(max(0.14, min(0.24, bg_L)), min(0.022, bg_C), bg_h)
    else:
        tuned_bg = oklch_to_hex(max(0.93, min(0.97, bg_L)), min(0.018, bg_C), bg_h)
    bg_hex = _nudge_non_tailwind(tuned_bg)

    accent_pool = [c for c in clusters if c[3] >= 0.055]
    if accent_pool:
        accent_pool.sort(key=lambda c: -(c[3] * (0.4 + 0.6 * min(1.0, (c[0] / total_px) * 6.0))))
        _, _, aL, aC, ah = accent_pool[0]
        target_L = max(0.56, min(0.72, aL)) if polarity == "dark" else max(0.42, min(0.58, aL))
        tuned_accent = oklch_to_hex(target_L, max(0.09, min(0.21, aC)), ah)
    else:
        tuned_accent = "#D46B43" if polarity == "dark" else "#B84A27"
    accent_hex = _nudge_non_tailwind(tuned_accent)

    pal = synthesize_oklch_theme(accent_hex, polarity=polarity, bg_hex=bg_hex, colorblind_safe=True)
    ink_hex = pal["semantic"]["text_primary"]
    accent_fill = pal["semantic"]["accent_fill"]
    accent_text = pal["semantic"]["accent_text"]
    theme = {
        "title": title or image_path.stem,
        "font_style": font_style,
        "polarity": polarity,
        "bg": pal["surfaces"]["surface_1"],
        "ink": ink_hex,
        "accent": accent_fill,
        "accent_text": accent_text,
        "chart_series": pal["chart_series"],
        "motion": "cinematic",
        "palette_source": str(image_path.name),
    }
    return {
        "ok": True,
        "source": str(image_path),
        "polarity": polarity,
        "theme": theme,
        "contrast_report": pal["contrast_report"],
        "shadow_tint": pal["shadow_tint"],
        "surfaces": pal["surfaces"],
        "chart_series": pal["chart_series"],
        "colorblind_safe": pal["colorblind_safe"],
        "tailwind_clean": pal["tailwind_clean"],
    }


def synthesize_from_seed_hex(
    seed_hex: str,
    *,
    title: str | None = None,
    font_style: str = "editorial-tech",
    polarity: str = "auto",
) -> dict[str, Any]:
    """仅凭单枚品牌主色 HEX 直接生成完整 OKLCH 主题配置（纯标准库，严格校验 HEX 合法性）。"""
    raw = str(seed_hex or "").strip()
    if not _STRICT_HEX_RE.match(raw):
        raise ValueError(f"非法的颜色值 --seed-hex：{seed_hex!r}（需要 #RRGGBB 或 #RGB）")
    pal = synthesize_oklch_theme(raw, polarity=polarity, colorblind_safe=True)
    theme = {
        "title": title or f"theme-{raw.lstrip('#').lower()}",
        "font_style": font_style,
        "polarity": pal["polarity"],
        "bg": pal["surfaces"]["surface_1"],
        "ink": pal["semantic"]["text_primary"],
        "accent": pal["semantic"]["accent_fill"],
        "accent_text": pal["semantic"]["accent_text"],
        "chart_series": pal["chart_series"],
        "motion": "refined",
        "palette_source": f"seed:{raw}",
    }
    return {
        "ok": True,
        "source": f"seed:{raw}",
        "polarity": pal["polarity"],
        "theme": theme,
        "contrast_report": pal["contrast_report"],
        "shadow_tint": pal["shadow_tint"],
        "surfaces": pal["surfaces"],
        "chart_series": pal["chart_series"],
        "colorblind_safe": pal["colorblind_safe"],
        "tailwind_clean": pal["tailwind_clean"],
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("image", type=Path, nargs="?", default=None, help="标杆参考图路径（PNG/JPG/WEBP）")
    parser.add_argument("--seed-hex", dest="seed_hex", default=None, help="可选：直接由单枚品牌色 #RRGGBB 合成完整 OKLCH 主题")
    parser.add_argument("--polarity", choices=("auto", "light", "dark"), default="auto", help="主题明暗极性（默认 auto）")
    parser.add_argument("--out", type=Path, help="可选：直接写入 web/theme.json 路径")
    parser.add_argument("--title", help="可选：写入 theme.json 的演示标题")
    parser.add_argument("--font-style", default="editorial-tech", help="字体预设（默认 editorial-tech）")
    parser.add_argument("--compact", action="store_true", help="输出单行紧凑 JSON 节省上下文 Token")
    args = parser.parse_args(argv)

    if args.seed_hex is not None:
        result = synthesize_from_seed_hex(
            args.seed_hex, title=args.title, font_style=args.font_style, polarity=args.polarity
        )
    elif args.image is not None:
        result = extract_visual_dna(
            args.image, title=args.title, font_style=args.font_style, polarity_override=args.polarity
        )
    else:
        parser.error("请提供参考图路径或 --seed-hex #RRGGBB。")

    if args.out:
        args.out.parent.mkdir(parents=True, exist_ok=True)
        args.out.write_text(json.dumps(result["theme"], ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        result["written"] = str(args.out)
    if args.compact:
        slim = {
            "ok": True, "polarity": result["polarity"], "bg": result["theme"]["bg"],
            "ink": result["theme"]["ink"], "accent": result["theme"]["accent"],
            "accent_text": result["theme"]["accent_text"],
            "contrast": result["contrast_report"],
            "shadow_tint": result["shadow_tint"],
        }
        if args.out:
            slim["written"] = str(args.out)
        print(json.dumps(slim, ensure_ascii=False))
    else:
        print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
