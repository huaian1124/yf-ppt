"""制作精细镂空卡片和保留内部暗部的硬件抠图。"""
from __future__ import annotations

import argparse
from pathlib import Path
import re
import sys

from PIL import Image, ImageChops, ImageDraw, ImageFont, ImageOps

sys.path.append(str(Path(__file__).resolve().parents[1] / "morph"))
from common import emit, protect_output


def numeral_font(font, size):
    if font:
        return ImageFont.truetype(str(font), size)
    for candidate in (Path("C:/Windows/Fonts/msyhbd.ttc"), "DejaVuSans-Bold.ttf"):
        try:
            return ImageFont.truetype(str(candidate), size)
        except OSError:
            continue
    raise ValueError("找不到粗体无衬线字体，请通过 --font 传入字体文件。")


def glass_card(width, height, number, font=None):
    if not (250 <= width <= 3840 and 210 <= height <= 2160):
        raise ValueError("卡片尺寸须容纳 148 px 的镂空数字。")
    if not re.fullmatch(r"[0-9]{1,3}", str(number)):
        raise ValueError("章节序号须为一至三位数字。")
    scale = 2
    w, h = width * scale, height * scale
    card = Image.new("RGBA", (w, h))
    draw = ImageDraw.Draw(card)
    radius = min(48, height // 5) * scale
    frame = (2, 2, w - 3, h - 3)
    draw.rounded_rectangle(frame, radius=radius, fill=(245, 249, 251, 219),
                           outline=(184, 211, 230, 232), width=4)
    draw.line((radius, 4, w - radius, 4), fill=(255, 255, 255, 250), width=3)
    draw.line((4, radius, 4, h - radius), fill=(249, 253, 255, 245), width=3)
    mask = Image.new("L", (w, h))
    text = ImageDraw.Draw(mask)
    face = numeral_font(font, 148 * scale)
    l, t, r, b = text.textbbox((0, 0), str(number), font=face)
    left = w - 58 * scale - (r - l)
    top = 34 * scale
    if left < radius or top + b - t >= h - radius:
        raise ValueError("镂空数字超出卡片可用区。")
    text.text((left - l, top - t), str(number), font=face, fill=255)
    card.putalpha(ImageChops.multiply(card.getchannel("A"), ImageOps.invert(mask)))
    # 记录最终输出里的镂空范围，正文和标识按同一坐标避让。
    x1, y1, x2, y2 = mask.resize((width, height), Image.Resampling.LANCZOS).getbbox()
    return card.resize((width, height), Image.Resampling.LANCZOS), (x1, y1, x2 - x1, y2 - y1)


def dark_cutout(image, threshold=23):
    import cv2
    import numpy as np
    from scipy import ndimage

    if not 0 < threshold < 128:
        raise ValueError("暗底相似度阈值须介于 1 和 127。")
    rgba = image.convert("RGBA")
    if rgba.getchannel("A").getextrema()[0] < 255:
        return rgba
    rgb = np.asarray(rgba.convert("RGB"))
    perimeter = np.concatenate((rgb[0], rgb[-1], rgb[:, 0], rgb[:, -1]), axis=0)
    background = np.median(perimeter, axis=0)
    similar = np.max(np.abs(rgb.astype("int16") - background), axis=2) <= threshold
    seeds = np.zeros_like(similar)
    seeds[[0, -1], :] = similar[[0, -1], :]
    seeds[:, [0, -1]] = similar[:, [0, -1]]
    outside = ndimage.binary_propagation(seeds, mask=similar)
    if not outside.any():
        raise ValueError("四边找不到可分离的背景，请检查来源或阈值。")
    inside = ndimage.binary_fill_holes(~outside)
    contours, _ = cv2.findContours(inside.astype("uint8"), cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
    if not contours:
        raise ValueError("未找到可用主体。")
    enclosed = cv2.drawContours(np.zeros_like(inside, dtype="uint8"), contours, -1, 1, cv2.FILLED)
    eroded = ndimage.binary_erosion(enclosed)
    components, count = ndimage.label(eroded if eroded.any() else enclosed)
    if not count:
        raise ValueError("未找到可用主体连通域。")
    sizes = np.bincount(components.ravel())
    keep = ndimage.binary_propagation(components == (1 + int(sizes[1:].argmax())), mask=enclosed.astype(bool))
    distance = ndimage.distance_transform_edt(keep)
    alpha = np.rint(np.minimum(distance / 1.6, 1) * 255).astype("uint8")
    colors = rgb.copy()
    solid = distance >= 2
    edge = keep & ~solid
    if solid.any() and edge.any():
        indices = ndimage.distance_transform_edt(~solid, return_distances=False, return_indices=True)
        colors[edge] = rgb[indices[0][edge], indices[1][edge]]
    return Image.fromarray(np.dstack((colors, alpha)))


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    modes = parser.add_subparsers(dest="mode", required=True)
    glass = modes.add_parser("glass", help="生成 2 倍超采样的透明镂空卡片")
    glass.add_argument("--size", required=True)
    glass.add_argument("--number", required=True)
    glass.add_argument("--font", type=Path)
    glass.add_argument("--out", type=Path, required=True)
    cutout = modes.add_parser("cutout", help="从边缘移除暗背景并保留内部暗部")
    cutout.add_argument("--in", dest="source", type=Path, required=True)
    cutout.add_argument("--out", type=Path, required=True)
    cutout.add_argument("--threshold", type=int, default=23)
    args = parser.parse_args()
    try:
        result = {"output": str(args.out)}
        if args.mode == "glass":
            width, height = map(int, args.size.lower().split("x"))
            image, hole = glass_card(width, height, args.number, args.font)
            result["hole_bbox_px"] = hole
        else:
            protect_output(args.out, args.source)
            with Image.open(args.source) as source:
                image = dark_cutout(ImageOps.exif_transpose(source), args.threshold)
        args.out.parent.mkdir(parents=True, exist_ok=True)
        image.save(args.out, format="PNG")
        emit(result)
    except (ImportError, OSError, ValueError) as exc:
        parser.exit(2, f"无法生成素材：{exc}\n")


if __name__ == "__main__":
    main()
