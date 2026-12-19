#!/usr/bin/env python3
"""yf-ppt v4.1.0 CleanShot X 式程序化截图保真装裱器。"""

from __future__ import annotations

import argparse
import json
import math
import sys
from pathlib import Path
from typing import Any

RATIO_PRESETS: dict[str, tuple[int, int]] = {
    "16:9": (1920, 1080),
    "16:10": (1920, 1200),
    "4:3": (1600, 1200),
    "1:1": (1280, 1280),
    "21:9": (2100, 900),
}

BACKDROP_STYLES: tuple[str, ...] = ("paper", "mist", "dusk", "obsidian", "swiss-grid")

PADDING_RATIOS: dict[str, float] = {
    "compact": 0.045,
    "standard": 0.08,
    "spacious": 0.125,
}

ALIGNMENTS: tuple[str, ...] = (
    "center",
    "top-left",
    "top-right",
    "bottom-left",
    "bottom-right",
    "left",
    "right",
)

CORNER_RADII: dict[str, int] = {
    "square": 0,
    "small": 14,
    "medium": 24,
}

SHADOW_STYLES: tuple[str, ...] = ("none", "soft", "editorial")

_BROWSER_BAR_HEIGHT = 36


def compute_frame_geometry(
    src_w: int,
    src_h: int,
    canvas_w: int,
    canvas_h: int,
    *,
    padding: str = "standard",
    alignment: str = "center",
    bar_h: int = 0,
) -> dict[str, int]:
    """纯标准库几何计算：严格等比 fit-contain，绝不裁切或拉伸原始截图内容。"""
    if src_w <= 0 or src_h <= 0:
        raise ValueError(f"原图尺寸必须为正整数，当前为 ({src_w}, {src_h})")
    if canvas_w <= 0 or canvas_h <= 0:
        raise ValueError(f"画布尺寸必须为正整数，当前为 ({canvas_w}, {canvas_h})")
    if bar_h < 0:
        raise ValueError(f"顶栏高度不能为负数，当前为 {bar_h}")
    if padding not in PADDING_RATIOS:
        raise ValueError(f"不支持的 padding: {padding!r}，可选值: {', '.join(PADDING_RATIOS)}")
    if alignment not in ALIGNMENTS:
        raise ValueError(f"不支持的 alignment: {alignment!r}，可选值: {', '.join(ALIGNMENTS)}")

    pad_ratio = PADDING_RATIOS[padding]
    pad_x = max(0, int(round(canvas_w * pad_ratio)))
    pad_y = max(0, int(round(canvas_h * pad_ratio)))

    avail_w = max(1, canvas_w - pad_x * 2)
    avail_h = max(1, canvas_h - pad_y * 2 - bar_h)

    scale = min(avail_w / src_w, avail_h / src_h)
    img_w = max(1, int(round(src_w * scale)))
    img_h = max(1, int(round(src_h * scale)))

    frame_w = img_w
    frame_h = img_h + bar_h

    min_x = pad_x
    max_x = max(min_x, canvas_w - pad_x - frame_w)
    min_y = pad_y
    max_y = max(min_y, canvas_h - pad_y - frame_h)

    if alignment in ("top-left", "bottom-left", "left"):
        frame_x = min_x
    elif alignment in ("top-right", "bottom-right", "right"):
        frame_x = max_x
    else:
        frame_x = int(round((canvas_w - frame_w) / 2))

    if alignment in ("top-left", "top-right"):
        frame_y = min_y
    elif alignment in ("bottom-left", "bottom-right"):
        frame_y = max_y
    else:
        frame_y = int(round((canvas_h - frame_h) / 2))

    frame_x = max(0, min(frame_x, max(0, canvas_w - frame_w)))
    frame_y = max(0, min(frame_y, max(0, canvas_h - frame_h)))

    return {
        "canvas_w": int(canvas_w),
        "canvas_h": int(canvas_h),
        "frame_x": int(frame_x),
        "frame_y": int(frame_y),
        "frame_w": int(frame_w),
        "frame_h": int(frame_h),
        "img_x": int(frame_x),
        "img_y": int(frame_y + bar_h),
        "img_w": int(img_w),
        "img_h": int(img_h),
        "bar_h": int(bar_h),
    }


def _parse_hex_color(value: str | None, fallback: tuple[int, int, int]) -> tuple[int, int, int]:
    """解析 #RRGGBB 或 #RGB 十六进制颜色字符串。"""
    if not value:
        return fallback
    s = value.strip().lstrip("#")
    if len(s) == 3:
        s = "".join(ch * 2 for ch in s)
    if len(s) != 6:
        raise ValueError(f"无效的十六进制颜色值: {value!r}")
    try:
        return (int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16))
    except ValueError as exc:
        raise ValueError(f"无效的十六进制颜色值: {value!r}") from exc


def _parse_redact_arg(raw: str) -> list[float]:
    """解析 CLI 传入的 'x,y,w,h' 归一化脱敏矩形参数。"""
    parts = [p.strip() for p in raw.split(",")]
    if len(parts) != 4:
        raise ValueError(f"--redact 参数格式应为 x,y,w,h，当前为: {raw!r}")
    try:
        vals = [float(p) for p in parts]
    except ValueError as exc:
        raise ValueError(f"--redact 参数必须为数字: {raw!r}") from exc
    return vals


def _lerp_rgb(
    c1: tuple[int, int, int],
    c2: tuple[int, int, int],
    t: float,
) -> tuple[int, int, int]:
    """对两个 RGB 三元组做线性插值。"""
    clamped = max(0.0, min(1.0, t))
    return (
        int(round(c1[0] + (c2[0] - c1[0]) * clamped)),
        int(round(c1[1] + (c2[1] - c1[1]) * clamped)),
        int(round(c1[2] + (c2[2] - c1[2]) * clamped)),
    )


def frame_screenshot(
    src_path: Path | str,
    out_path: Path | str,
    *,
    ratio: str = "16:10",
    backdrop: str = "mist",
    padding: str = "standard",
    alignment: str = "center",
    corners: str = "small",
    shadow: str = "editorial",
    accent_hex: str | None = None,
    redact_boxes: list[list[float]] | None = None,
    browser_bar: bool = False,
    width: int | None = None,
    height: int | None = None,
) -> dict[str, Any]:
    """执行截图脱敏、托底画布合成、等比缩放、圆角窗口顶栏与接触柔影装裱。"""
    # 按要求延迟导入 Pillow，确保纯标准库环境下 import frame_screenshot 零报错
    from PIL import Image, ImageDraw, ImageFilter

    if ratio not in RATIO_PRESETS:
        raise ValueError(f"不支持的 ratio: {ratio!r}，可选值: {', '.join(RATIO_PRESETS)}")
    if backdrop not in BACKDROP_STYLES:
        raise ValueError(f"不支持的 backdrop: {backdrop!r}，可选值: {', '.join(BACKDROP_STYLES)}")
    if corners not in CORNER_RADII:
        raise ValueError(f"不支持的 corners: {corners!r}，可选值: {', '.join(CORNER_RADII)}")
    if shadow not in SHADOW_STYLES:
        raise ValueError(f"不支持的 shadow: {shadow!r}，可选值: {', '.join(SHADOW_STYLES)}")

    src = Path(src_path)
    out = Path(out_path)
    if not src.is_file():
        raise FileNotFoundError(f"找不到原始截图文件: {src}")

    preset_w, preset_h = RATIO_PRESETS[ratio]
    canvas_w = int(width) if width is not None else preset_w
    canvas_h = int(height) if height is not None else preset_h

    with Image.open(src) as raw_img:
        src_img = raw_img.convert("RGBA")

    # 1. 归一化脱敏打码
    redacted_count = 0
    if redact_boxes:
        sw, sh = src_img.size
        for box in redact_boxes:
            if len(box) != 4:
                raise ValueError(f"redact_boxes 每项必须包含 4 个数值 [x, y, w, h]，当前为: {box!r}")
            x_pct, y_pct, w_pct, h_pct = (float(v) for v in box)
            if w_pct <= 0 or h_pct <= 0:
                continue
            x0 = max(0, min(sw, int(round(x_pct / 100.0 * sw))))
            y0 = max(0, min(sh, int(round(y_pct / 100.0 * sh))))
            x1 = max(0, min(sw, int(round((x_pct + w_pct) / 100.0 * sw))))
            y1 = max(0, min(sh, int(round((y_pct + h_pct) / 100.0 * sh))))
            if x1 > x0 and y1 > y0:
                region = src_img.crop((x0, y0, x1, y1))
                blurred = region.filter(ImageFilter.GaussianBlur(radius=18))
                src_img.paste(blurred, (x0, y0))
                redacted_count += 1

    # 2. 计算严格等比几何布局
    bar_h = _BROWSER_BAR_HEIGHT if browser_bar else 0
    geo = compute_frame_geometry(
        src_img.width,
        src_img.height,
        canvas_w,
        canvas_h,
        padding=padding,
        alignment=alignment,
        bar_h=bar_h,
    )

    # 3. 程序化绘制托底画布
    default_accents: dict[str, tuple[int, int, int]] = {
        "paper": (168, 59, 45),
        "mist": (47, 93, 124),
        "dusk": (201, 164, 106),
        "obsidian": (148, 163, 184),
        "swiss-grid": (0, 47, 167),
    }
    accent_rgb = _parse_hex_color(accent_hex, default_accents[backdrop])

    canvas = Image.new("RGBA", (canvas_w, canvas_h), (246, 247, 249, 255))
    draw = ImageDraw.Draw(canvas, "RGBA")

    if backdrop == "paper":
        top_c, bot_c = (247, 242, 232), (235, 227, 213)
        for y in range(canvas_h):
            r, g, b = _lerp_rgb(top_c, bot_c, y / max(1, canvas_h - 1))
            draw.line([(0, y), (canvas_w, y)], fill=(r, g, b, 255))
        # 宣纸轻纹理斜细线
        for i in range(0, canvas_w + canvas_h, 28):
            draw.line([(i, 0), (i - canvas_h, canvas_h)], fill=(120, 104, 82, 8), width=1)
    elif backdrop == "mist":
        top_c, bot_c = (250, 251, 253), (233, 238, 245)
        for y in range(canvas_h):
            r, g, b = _lerp_rgb(top_c, bot_c, y / max(1, canvas_h - 1))
            draw.line([(0, y), (canvas_w, y)], fill=(r, g, b, 255))
        glow = Image.new("RGBA", (canvas_w, canvas_h), (0, 0, 0, 0))
        gd = ImageDraw.Draw(glow, "RGBA")
        gx, gy = int(canvas_w * 0.82), int(canvas_h * 0.16)
        gr = int(min(canvas_w, canvas_h) * 0.48)
        gd.ellipse((gx - gr, gy - gr, gx + gr, gy + gr), fill=(*accent_rgb, 28))
        glow = glow.filter(ImageFilter.GaussianBlur(radius=90))
        canvas.alpha_composite(glow)
    elif backdrop == "dusk":
        top_c, bot_c = (24, 29, 41), (13, 16, 23)
        for y in range(canvas_h):
            r, g, b = _lerp_rgb(top_c, bot_c, y / max(1, canvas_h - 1))
            draw.line([(0, y), (canvas_w, y)], fill=(r, g, b, 255))
        glow = Image.new("RGBA", (canvas_w, canvas_h), (0, 0, 0, 0))
        gd = ImageDraw.Draw(glow, "RGBA")
        g1_r = int(min(canvas_w, canvas_h) * 0.55)
        gd.ellipse(
            (int(canvas_w * 0.78) - g1_r, int(canvas_h * 0.18) - g1_r, int(canvas_w * 0.78) + g1_r, int(canvas_h * 0.18) + g1_r),
            fill=(*accent_rgb, 56),
        )
        g2_r = int(min(canvas_w, canvas_h) * 0.50)
        gd.ellipse(
            (int(canvas_w * 0.16) - g2_r, int(canvas_h * 0.85) - g2_r, int(canvas_w * 0.16) + g2_r, int(canvas_h * 0.85) + g2_r),
            fill=(62, 86, 138, 60),
        )
        glow = glow.filter(ImageFilter.GaussianBlur(radius=110))
        canvas.alpha_composite(glow)
    elif backdrop == "obsidian":
        top_c, bot_c = (26, 28, 34), (10, 11, 14)
        for y in range(canvas_h):
            r, g, b = _lerp_rgb(top_c, bot_c, y / max(1, canvas_h - 1))
            draw.line([(0, y), (canvas_w, y)], fill=(r, g, b, 255))
        glow = Image.new("RGBA", (canvas_w, canvas_h), (0, 0, 0, 0))
        gd = ImageDraw.Draw(glow, "RGBA")
        gr = int(min(canvas_w, canvas_h) * 0.52)
        gd.ellipse(
            (canvas_w // 2 - gr, int(canvas_h * 0.12) - gr, canvas_w // 2 + gr, int(canvas_h * 0.12) + gr),
            fill=(203, 213, 225, 32),
        )
        glow = glow.filter(ImageFilter.GaussianBlur(radius=100))
        canvas.alpha_composite(glow)
    elif backdrop == "swiss-grid":
        canvas = Image.new("RGBA", (canvas_w, canvas_h), (247, 247, 245, 255))
        draw = ImageDraw.Draw(canvas, "RGBA")
        step = 48
        for x in range(0, canvas_w, step):
            draw.line([(x, 0), (x, canvas_h)], fill=(17, 17, 17, 14), width=1)
        for y in range(0, canvas_h, step):
            draw.line([(0, y), (canvas_w, y)], fill=(17, 17, 17, 14), width=1)
        for x in range(0, canvas_w, step):
            for y in range(0, canvas_h, step):
                draw.ellipse((x - 1, y - 1, x + 1, y + 1), fill=(*accent_rgb, 48))

    # 4. 组装窗口内容（可选极简顶栏 + LANCZOS 缩放截图）
    resized_shot = src_img.resize((geo["img_w"], geo["img_h"]), Image.Resampling.LANCZOS)
    frame_img = Image.new("RGBA", (geo["frame_w"], geo["frame_h"]), (255, 255, 255, 255))
    if browser_bar:
        bar_bg = (30, 34, 42, 255) if backdrop in ("dusk", "obsidian") else (243, 244, 246, 255)
        bar_sep = (255, 255, 255, 26) if backdrop in ("dusk", "obsidian") else (15, 23, 42, 22)
        dot_color = (148, 163, 184, 185) if backdrop in ("dusk", "obsidian") else (156, 163, 175, 210)
        bar_draw = ImageDraw.Draw(frame_img, "RGBA")
        bar_draw.rectangle([(0, 0), (geo["frame_w"], bar_h)], fill=bar_bg)
        bar_draw.line([(0, bar_h - 1), (geo["frame_w"], bar_h - 1)], fill=bar_sep, width=1)
        cy = bar_h // 2
        for i in range(3):
            cx = 20 + i * 20
            bar_draw.ellipse((cx - 5, cy - 5, cx + 5, cy + 5), fill=dot_color)
    frame_img.paste(resized_shot, (0, bar_h), resized_shot)

    radius = CORNER_RADII[corners]
    fx, fy, fw, fh = geo["frame_x"], geo["frame_y"], geo["frame_w"], geo["frame_h"]

    # 5. 双层接触柔影
    if shadow != "none":
        shadow_layer = Image.new("RGBA", (canvas_w, canvas_h), (0, 0, 0, 0))
        sd = ImageDraw.Draw(shadow_layer, "RGBA")
        if shadow == "editorial":
            sd.rounded_rectangle(
                (fx, fy + 26, fx + fw, fy + fh + 26),
                radius=radius,
                fill=(0, 0, 0, 68),
            )
            far_shadow = shadow_layer.filter(ImageFilter.GaussianBlur(radius=34))
            near_layer = Image.new("RGBA", (canvas_w, canvas_h), (0, 0, 0, 0))
            nd = ImageDraw.Draw(near_layer, "RGBA")
            nd.rounded_rectangle(
                (fx, fy + 6, fx + fw, fy + fh + 6),
                radius=radius,
                fill=(0, 0, 0, 48),
            )
            near_shadow = near_layer.filter(ImageFilter.GaussianBlur(radius=9))
            canvas.alpha_composite(far_shadow)
            canvas.alpha_composite(near_shadow)
        elif shadow == "soft":
            sd.rounded_rectangle(
                (fx, fy + 14, fx + fw, fy + fh + 14),
                radius=radius,
                fill=(0, 0, 0, 46),
            )
            canvas.alpha_composite(shadow_layer.filter(ImageFilter.GaussianBlur(radius=22)))

    # 6. 2x 超采样抗锯齿圆角蒙版
    if radius > 0:
        mask_2x = Image.new("L", (fw * 2, fh * 2), 0)
        md = ImageDraw.Draw(mask_2x)
        md.rounded_rectangle((0, 0, fw * 2 - 1, fh * 2 - 1), radius=radius * 2, fill=255)
        mask = mask_2x.resize((fw, fh), Image.Resampling.LANCZOS)
        canvas.paste(frame_img, (fx, fy), mask)
    else:
        canvas.alpha_composite(frame_img, dest=(fx, fy))

    # 7. 1px 半透明细边发丝描边
    border_layer = Image.new("RGBA", (canvas_w, canvas_h), (0, 0, 0, 0))
    bd = ImageDraw.Draw(border_layer, "RGBA")
    border_color = (255, 255, 255, 48) if backdrop in ("dusk", "obsidian") else (15, 23, 42, 34)
    bd.rounded_rectangle((fx, fy, fx + fw - 1, fy + fh - 1), radius=radius, outline=border_color, width=1)
    canvas.alpha_composite(border_layer)

    # 8. 保存输出文件
    out.parent.mkdir(parents=True, exist_ok=True)
    suffix = out.suffix.lower()
    if suffix in (".jpg", ".jpeg"):
        canvas.convert("RGB").save(out, format="JPEG", quality=94, optimize=True)
    else:
        canvas.save(out, format="PNG", optimize=True)

    return {
        "ok": True,
        "out_path": str(out),
        "size": [canvas_w, canvas_h],
        "geometry": geo,
        "redacted_count": redacted_count,
        "backdrop": backdrop,
        "ratio": ratio,
    }


def main(argv: list[str] | None = None) -> int:
    """命令行入口。"""
    parser = argparse.ArgumentParser(
        prog="frame_screenshot.py",
        description="CleanShot X 式程序化截图保真装裱器",
    )
    parser.add_argument("src_path", help="原始截图路径")
    parser.add_argument("--out", required=True, help="输出文件路径（PNG/JPG）")
    parser.add_argument("--ratio", default="16:10", choices=tuple(RATIO_PRESETS), help="目标画布比例")
    parser.add_argument("--backdrop", default="mist", choices=BACKDROP_STYLES, help="托底画布风格")
    parser.add_argument("--padding", default="standard", choices=tuple(PADDING_RATIOS), help="留白档位")
    parser.add_argument("--alignment", default="center", choices=ALIGNMENTS, help="截图对齐方式")
    parser.add_argument("--corners", default="small", choices=tuple(CORNER_RADII), help="圆角档位")
    parser.add_argument("--shadow", default="editorial", choices=SHADOW_STYLES, help="接触柔影风格")
    parser.add_argument("--accent", default=None, help="自定义强调色 HEX（如 #002FA7）")
    parser.add_argument(
        "--redact",
        action="append",
        default=[],
        help="可重复传入脱敏区域 x,y,w,h（百分比 0..100）",
    )
    parser.add_argument("--browser-bar", action="store_true", help="绘制极简 36px 窗口顶栏")
    parser.add_argument("--width", type=int, default=None, help="自定义输出宽度（像素）")
    parser.add_argument("--height", type=int, default=None, help="自定义输出高度（像素）")
    parser.add_argument("--compact", action="store_true", help="以紧凑单行 JSON 输出结果")
    args = parser.parse_args(argv)

    try:
        redact_boxes = [_parse_redact_arg(item) for item in args.redact] if args.redact else None
        result = frame_screenshot(
            args.src_path,
            args.out,
            ratio=args.ratio,
            backdrop=args.backdrop,
            padding=args.padding,
            alignment=args.alignment,
            corners=args.corners,
            shadow=args.shadow,
            accent_hex=args.accent,
            redact_boxes=redact_boxes,
            browser_bar=args.browser_bar,
            width=args.width,
            height=args.height,
        )
    except Exception as exc:
        err = {"ok": False, "error": str(exc)}
        print(json.dumps(err, ensure_ascii=False), file=sys.stderr)
        return 1

    if args.compact:
        print(json.dumps(result, ensure_ascii=False, separators=(",", ":")))
    else:
        print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
