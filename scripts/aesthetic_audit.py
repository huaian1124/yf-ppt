"""自动化美学与灰度分层量化审计工具（融合 yf-aesthetic 第 14/16 条）。

对已渲染的幻灯片 PNG 目录执行：
1. 自动合成全彩 4×N 总览图（overview-color.png）与黑白灰度分层总览图（overview-grayscale.png）；
2. 逐页计算灰度有效动态范围（P95 - P05）、中位明度与明暗分布，检出“去色后灰成一团缺乏主次”的平庸页；
3. 支持 --compact 单行输出，极低 Token 消耗。
"""
from __future__ import annotations

import argparse
import json
import math
from pathlib import Path
from typing import Any

from PIL import Image, ImageOps


def _percentile(hist: list[int], total: int, pct: float) -> int:
    target = total * pct
    acc = 0
    for val, cnt in enumerate(hist):
        acc += cnt
        if acc >= target:
            return val
    return 255


def analyze_slide_image(path: Path) -> dict[str, Any]:
    with Image.open(path) as raw:
        gray = ImageOps.grayscale(raw.convert("RGB"))
        # 缩采样到 480 宽加速且保留全图宏观亮度分布
        w, h = gray.size
        if w > 480:
            gray = gray.resize((480, max(1, round(h * 480 / w))), Image.Resampling.BILINEAR)
        hist = gray.histogram()
        total = max(1, sum(hist))
        p01 = _percentile(hist, total, 0.01)
        p50 = _percentile(hist, total, 0.50)
        p99 = _percentile(hist, total, 0.99)
        span = p99 - p01
        dark_pct = round(sum(hist[:72]) / total, 3)
        mid_pct = round(sum(hist[72:184]) / total, 3)
        bright_pct = round(sum(hist[184:]) / total, 3)
        polarity = "dark" if p50 < 120 else "light"
        return {
            "file": path.name,
            "polarity": polarity,
            "p01": p01,
            "p50": p50,
            "p99": p99,
            "gray_span": span,
            "zones": {"dark": dark_pct, "mid": mid_pct, "bright": bright_pct},
            "flat_warning": span < 110,
        }


def audit_render_dir(render_dir: Path, *, write_overviews: bool = True) -> dict[str, Any]:
    pngs = sorted(
        p for p in render_dir.glob("*.png")
        if not any(tok in p.name.lower() for tok in ("overview", "grayscale", "grid"))
    )
    if not pngs:
        return {"ok": False, "slides": 0, "warnings": [], "errors": [f"未在 {render_dir} 找到单页渲染 PNG。"]}

    pages = [analyze_slide_image(p) for p in pngs]
    warnings: list[str] = []
    for idx, row in enumerate(pages, 1):
        if row["flat_warning"]:
            warnings.append(
                f"第 {idx} 页（{row['file']}）灰度动态范围仅 {row['gray_span']}（P01={row['p01']}, P99={row['p99']}），去色后层次偏平，建议拉开字号/明度对比。"
            )

    polarities = [r["polarity"] for r in pages]
    has_rhythm = len(set(polarities)) >= 2 if len(pages) >= 4 else True
    min_span = min(r["gray_span"] for r in pages)
    avg_span = round(sum(r["gray_span"] for r in pages) / len(pages), 1)

    outputs: dict[str, str] = {}
    if write_overviews:
        cols = 4 if len(pngs) >= 4 else len(pngs)
        rows = math.ceil(len(pngs) / cols)
        tw, th = 480, 270
        grid = Image.new("RGB", (cols * tw + (cols + 1) * 5, rows * th + (rows + 1) * 5), (15, 23, 42))
        for idx, p in enumerate(pngs):
            r, c = divmod(idx, cols)
            with Image.open(p) as im:
                grid.paste(im.convert("RGB").resize((tw, th), Image.Resampling.LANCZOS), (c * (tw + 5) + 5, r * (th + 5) + 5))
        color_out = render_dir / "overview-color.png"
        gray_out = render_dir / "overview-grayscale.png"
        grid.save(color_out)
        ImageOps.grayscale(grid).save(gray_out)
        outputs = {"color_overview": str(color_out), "grayscale_overview": str(gray_out)}

    return {
        "ok": True,
        "slides": len(pages),
        "grayscale_summary": {
            "min_span": min_span,
            "avg_span": avg_span,
            "dark_pages": polarities.count("dark"),
            "light_pages": polarities.count("light"),
            "has_polarity_rhythm": has_rhythm,
            "all_clear_hierarchy": not any(r["flat_warning"] for r in pages),
        },
        "outputs": outputs,
        "warnings": warnings,
        "pages": pages,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("render_dir", type=Path, help="包含单页 PNG 渲染图的目录")
    parser.add_argument("--no-overviews", action="store_true", help="仅做灰度分层量化分析，不写出拼图")
    parser.add_argument("--compact", action="store_true", help="输出单行精简摘要，降低上下文 Token 消耗")
    args = parser.parse_args()
    res = audit_render_dir(args.render_dir, write_overviews=not args.no_overviews)
    if args.compact:
        slim = {
            "ok": res["ok"],
            "slides": res["slides"],
            "grayscale_summary": res.get("grayscale_summary"),
            "outputs": res.get("outputs"),
            "warnings": res.get("warnings"),
        }
        print(json.dumps(slim, ensure_ascii=False))
    else:
        print(json.dumps(res, ensure_ascii=False, indent=2))
    raise SystemExit(0 if res["ok"] else 2)


if __name__ == "__main__":
    main()
