"""生成带透明通道的青紫光环。"""
from __future__ import annotations

import argparse
from pathlib import Path

import numpy as np
from PIL import Image, ImageColor, ImageDraw, ImageFilter

from common import emit

WORK_SIZE = (2400, 1680)
SIZE = (1800, 1260)


def make_ring(width=SIZE[0], green=None, purple=None):
    if width <= 0:
        raise ValueError("输出宽度必须为正。")
    x = np.linspace(-1, 1, WORK_SIZE[0], dtype=np.float32)[None, :]
    y = np.linspace(-1, 1, WORK_SIZE[1], dtype=np.float32)[:, None]
    angle = np.arctan2(y, x)
    tint = (.5 + .5 * np.cos(angle + .6))[:, :, None]
    variation = np.sin(2 * angle)[:, :, None]
    start = np.array(green, dtype=np.float32) if green is not None else (
        np.float32([90, 212.5, 192.5]) + variation * np.float32([20, 7.5, 7.5])
    )
    end = np.array(purple, dtype=np.float32) if purple is not None else (
        np.float32([135, 147.5, 237.5]) + variation * np.float32([15, 17.5, 7.5])
    )
    glass = Image.fromarray(np.rint(start * (1 - tint) + end * tint).astype("uint8")).convert("RGBA")
    ring = Image.new("RGBA", WORK_SIZE)
    outline = (185, 168, 2214, 1511)
    for inset, stroke, alpha, blur in ((0, 0, 26, 60), (-16, 4, 104, 3),
                                      (-10, 70, 126, 34), (0, 22, 224, 0), (9, 4, 210, 0)):
        mask = Image.new("L", WORK_SIZE)
        coords = (outline[0] + inset, outline[1] + inset, outline[2] - inset, outline[3] - inset)
        draw = ImageDraw.Draw(mask)
        if stroke:
            draw.ellipse(coords, outline=alpha, width=stroke)
        else:
            draw.ellipse(coords, fill=alpha)
        glass.putalpha(mask.filter(ImageFilter.GaussianBlur(blur)) if blur else mask)
        ring.alpha_composite(glass)
    return ring.resize((width, max(1, round(width * SIZE[1] / SIZE[0]))), Image.Resampling.LANCZOS)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out", type=Path, required=True)
    parser.add_argument("--size", type=int, default=SIZE[0], help="输出宽度，等比计算高度")
    parser.add_argument("--green", help="覆盖青色端点的十六进制颜色")
    parser.add_argument("--purple", help="覆盖淡紫端点的十六进制颜色")
    args = parser.parse_args()
    try:
        colors = tuple(ImageColor.getcolor(color, "RGB") if color else None for color in (args.green, args.purple))
        ring = make_ring(args.size, *colors)
        args.out.parent.mkdir(parents=True, exist_ok=True)
        ring.save(args.out, format="PNG")
        emit({"output": str(args.out), "size": ring.size})
    except (OSError, ValueError) as err:
        parser.exit(2, f"光环生成失败：{err}\n")


if __name__ == "__main__":
    main()
