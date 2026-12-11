"""从参考图（海报/官网/PPT 截图）自动提取视觉 DNA 调色板并生成零 Tailwind 的 web/theme.json。"""
from __future__ import annotations

import argparse
import json
from pathlib import Path
import sys
from typing import Any

from PIL import Image

sys.path.insert(0, str(Path(__file__).resolve().parent))
from motion_kit.palette import (
    TAILWIND_BANNED_HEXES,
    build_aesthetic_palette,
    hex_to_oklch,
    oklch_to_hex,
)


def _nudge_away_from_tailwind(hex_str: str) -> str:
    """若采样色恰好落在 Tailwind 默认禁用原值，沿 OKLCH 微调亮度/色相（人眼几乎无感且 100% 避开）。"""
    clean = hex_str.strip().lstrip("#").upper()
    if clean not in TAILWIND_BANNED_HEXES:
        return f"#{clean}"
    L, C, h = hex_to_oklch(clean)
    for dL, dh in ((0.014, 4.0), (-0.014, -4.0), (0.022, 8.0), (-0.022, -8.0)):
        cand = oklch_to_hex(max(0.06, min(0.96, L + dL)), C, (h + dh) % 360.0)
        if cand.lstrip("#").upper() not in TAILWIND_BANNED_HEXES:
            return cand
    return oklch_to_hex(max(0.08, min(0.94, L + 0.03)), max(0.01, C * 0.92), (h + 11.0) % 360.0)


def extract_visual_dna(image_path: Path, *, title: str | None = None, font_style: str = "editorial-tech") -> dict[str, Any]:
    """量化采样参考图，提取主导背景极性、定制底色、品牌主色与完整 OKLCH 令牌。"""
    with Image.open(image_path) as raw:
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

    # 主导底色：取占比最高且偏低彩度（优先背景面）的颜色，自动避开纯黑死白与 Tailwind 原值
    bg_candidates = [c for c in clusters if c[3] <= 0.09] or clusters
    _, raw_bg, bg_L, bg_C, bg_h = bg_candidates[0]
    polarity = "dark" if bg_L < 0.52 else "light"
    if polarity == "dark":
        tuned_bg = oklch_to_hex(max(0.14, min(0.24, bg_L)), min(0.022, bg_C), bg_h)
    else:
        tuned_bg = oklch_to_hex(max(0.93, min(0.97, bg_L)), min(0.018, bg_C), bg_h)
    bg_hex = _nudge_away_from_tailwind(tuned_bg)

    # 品牌强调色：按 彩度×对数占比 选出最鲜明且非灰阶的代表色，校准对比度并避开 AI 紫蓝/Tailwind 原值
    accent_pool = [c for c in clusters if c[3] >= 0.055]
    if accent_pool:
        accent_pool.sort(key=lambda c: -(c[3] * (0.4 + 0.6 * min(1.0, (c[0] / total_px) * 6.0))))
        _, _, aL, aC, ah = accent_pool[0]
        target_L = max(0.56, min(0.72, aL)) if polarity == "dark" else max(0.42, min(0.58, aL))
        tuned_accent = oklch_to_hex(target_L, max(0.09, min(0.21, aC)), ah)
    else:
        # 黑白单色参考图回退至克制赤陶点缀
        tuned_accent = "#D46B43" if polarity == "dark" else "#B84A27"
    accent_hex = _nudge_away_from_tailwind(tuned_accent)

    pal = build_aesthetic_palette(accent_hex, polarity, bg_hex)
    ink_hex = _nudge_away_from_tailwind(pal["semantic"]["text_primary"])
    accent_fill = _nudge_away_from_tailwind(pal["semantic"]["accent_fill"])
    accent_text = _nudge_away_from_tailwind(pal["semantic"]["accent_text"])
    theme = {
        "title": title or image_path.stem,
        "font_style": font_style,
        "polarity": polarity,
        "bg": bg_hex,
        "ink": ink_hex,
        "accent": accent_fill,
        "accent_text": accent_text,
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
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("image", type=Path, help="标杆参考图路径（PNG/JPG/WEBP）")
    parser.add_argument("--out", type=Path, help="可选：直接写入 web/theme.json 路径")
    parser.add_argument("--title", help="可选：写入 theme.json 的演示标题")
    parser.add_argument("--font-style", default="editorial-tech", help="字体预设（默认 editorial-tech）")
    parser.add_argument("--compact", action="store_true", help="输出单行紧凑 JSON 节省上下文 Token")
    args = parser.parse_args(argv)

    result = extract_visual_dna(args.image, title=args.title, font_style=args.font_style)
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
