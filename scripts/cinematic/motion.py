"""从原创或已获授权的图片逐帧生成静音 1080p 120 fps PPT 动效。"""
from __future__ import annotations

import argparse
import math
from pathlib import Path
import subprocess

import cv2
import numpy as np
from PIL import Image, ImageOps

from video import HIGH_QUALITY_PRESET, PRESETS, binary, emit, prepare, protect_output

PRESET = HIGH_QUALITY_PRESET
(WIDTH, HEIGHT), FPS, _, _ = PRESETS[PRESET]
SECONDS = 4
FRAME_COUNT = SECONDS * FPS


def read_photo(path):
    with Image.open(path) as image:
        image = ImageOps.exif_transpose(image).convert("RGB")
        return np.asarray(ImageOps.fit(image, (WIDTH, HEIGHT), Image.Resampling.LANCZOS))


def pulse(t):
    return (1 - math.cos(math.tau * t)) / 2


def blend(first, second, weight):
    return cv2.blendLinear(first, second, 1 - weight, weight)


def grid():
    return (np.arange(WIDTH, dtype=np.float32)[None, :],
            np.arange(HEIGHT, dtype=np.float32)[:, None])


def annulus(photo, center, inner, outer, brightness):
    cx, cy = center
    radius = outer + 2
    rgb = cv2.convertScaleAbs(photo[cy-radius:cy+radius+1, cx-radius:cx+radius+1], alpha=brightness)
    alpha = np.zeros(rgb.shape[:2], np.uint8)
    for start in range(0, 360, 90):
        angle = np.deg2rad(np.linspace(start + 2.2, start + 87.8, 100))
        rays = np.column_stack((np.cos(angle), np.sin(angle)))
        vertices = np.concatenate((outer * rays, inner * rays[::-1])) + radius
        cv2.fillPoly(alpha, [np.rint(vertices).astype(np.int32)], 255, cv2.LINE_AA)
    edge = cv2.subtract(alpha, cv2.erode(alpha, np.ones((3, 3), np.uint8)))
    rgb = cv2.add(rgb, cv2.cvtColor(edge // 6, cv2.COLOR_GRAY2RGB))
    return np.dstack((rgb, alpha))


def composite_ring(frame, layer, cx, cy, angle, scale):
    origin = layer.shape[0] // 2
    radius = math.ceil(origin * scale) + 2
    x0, x1 = max(0, int(cx) - radius), min(WIDTH, int(cx) + radius + 1)
    y0, y1 = max(0, int(cy) - radius), min(HEIGHT, int(cy) + radius + 1)
    transform = cv2.getRotationMatrix2D((origin, origin), angle, scale)
    transform[:, 2] += (cx - origin - x0, cy - origin - y0)
    rotated = cv2.warpAffine(layer, transform, (x1 - x0, y1 - y0))
    weight = rotated[:, :, 3].astype(np.float32) / 255
    roi = frame[y0:y1, x0:x1]
    roi[:] = blend(roi, rotated[:, :, :3], weight)


def rings(photo):
    center = (1250, 555)
    base = cv2.convertScaleAbs(photo, alpha=.67, beta=5)
    specs = ((95, 174, 1.18, 1.05), (191, 276, 1.07, -.76), (295, 395, 1.10, .61))
    layers = [(annulus(photo, center, inner, outer, light), speed)
              for inner, outer, light, speed in specs]

    def draw(t):
        progress = pulse(t)
        twist = 46 * math.sin(math.tau * t) + 42 * progress
        cx, cy = center[0] - 153 * progress, center[1] + 24 * math.sin(math.tau * t)
        scale = .89 + .90 * progress
        frame = base.copy()
        for index, (layer, speed) in enumerate(layers):
            composite_ring(frame, layer, cx, cy, twist * speed + index * 6, scale)
        return frame

    return draw


def spotlight(photo):
    x, y = grid()
    dark = cv2.convertScaleAbs(photo, alpha=.12, beta=3)
    anchor = (1260, -35)
    glow_y, glow_x = np.ogrid[-48:49, -48:49]
    glow = np.exp(-(glow_x * glow_x + glow_y * glow_y) / 540).astype(np.float32)

    def draw(t):
        swing = math.sin(2 * math.tau * t - .3)
        start = pulse(t)
        reveal = min(1, start * 1.12) ** 4
        cx = round(anchor[0] + 235 * swing)
        cy = round(562 - 51 * swing * swing)
        distance = np.sqrt((x - cx) ** 2 + (y - cy) ** 2)
        radius = 288 + 1260 * reveal
        matte = np.clip((radius - distance) / (112 + 130 * reveal), 0, 1)
        matte *= matte * (3 - 2 * matte)
        frame = blend(dark, photo, matte)
        # 摆锤光点和章节弧线在风景 完全展开前后交接。
        strength = 1 - .86 * reveal
        thread = tuple(round(value * strength + 33 * (1 - strength)) for value in (247, 224, 167))
        cv2.line(frame, anchor, (cx, cy), thread, 2, cv2.LINE_AA)
        region = frame[cy-48:cy+49, cx-48:cx+49]
        light = np.empty_like(region)
        light[:] = (255, 234, 178)
        region[:] = blend(region, light, glow * strength)
        for radius_mark in (234, 306):
            cv2.ellipse(frame, (1370, 545), (radius_mark, radius_mark), 0, 209, 324,
                        (round(41 + 79 * reveal), round(61 + 66 * reveal), 69), 1, cv2.LINE_AA)
        return frame

    return draw


def window(first, second):
    x, y = grid()
    distance = np.sqrt((x - (WIDTH + 112)) ** 2 + (y - 515) ** 2)
    # 固定边框始终可见，幕片在取景框内沿圆弧移动。
    inside = np.full((HEIGHT, WIDTH), 0, np.uint8)
    contour = np.array([(128, 73), (1758, 73), (1863, 171), (1863, 923),
                        (1782, 1009), (118, 1009), (57, 924), (57, 156)], dtype=np.int32)
    cv2.fillConvexPoly(inside, contour, 255)
    bezel = np.full_like(first, (9, 18, 26))
    cv2.polylines(bezel, [contour], True, (84, 99, 104), 7, cv2.LINE_AA)
    cv2.line(bezel, (140, 54), (1737, 54), (36, 57, 68), 2, cv2.LINE_AA)
    cv2.line(bezel, (137, 1030), (1750, 1030), (36, 57, 68), 2, cv2.LINE_AA)

    def draw(t):
        shift = 12 * math.sin(math.tau * t)
        sway = pulse(t)
        stop = -58 + 2290 * sway
        matte = np.clip((stop - distance + 68) / 78, 0, 1)
        transformed = []
        for direction, photo in ((1, first), (-1, second)):
            transform = cv2.getRotationMatrix2D((WIDTH / 2, HEIGHT / 2), direction * shift / 28, 1.035)
            transform[0, 2] += direction * shift
            transformed.append(cv2.warpAffine(photo, transform, (WIDTH, HEIGHT), borderMode=cv2.BORDER_REFLECT_101))
        mixed = blend(*transformed, matte)
        # 用窄亮面和深色边缝增加遮罩的层次，亮面只随边缘运动。
        edge = np.clip(1 - np.abs(distance - stop + 14) / 27, 0, 1)
        shadow = np.clip(1 - np.abs(distance - stop - 12) / 22, 0, 1)
        shaded = cv2.convertScaleAbs(mixed, alpha=.64)
        mixed = blend(mixed, shaded, shadow * .61)
        lifted = cv2.convertScaleAbs(mixed, alpha=.92, beta=25)
        mixed = blend(mixed, lifted, edge * .82)
        return cv2.copyTo(mixed, inside, bezel.copy())

    return draw


EFFECTS = {"rings": rings, "spotlight": spotlight, "window": window}


def render(effect, images, output, poster, ffmpeg, ffprobe):
    required = 2 if effect == "window" else 1
    if len(images) != required:
        raise ValueError(f"{effect} 需要 {required} 张图片。")
    protect_output(output, poster, *images)
    protect_output(poster, *images)
    draw = EFFECTS[effect](*(read_photo(image) for image in images))
    frames = (draw(index / FRAME_COUNT) for index in range(FRAME_COUNT))
    return {"effect": effect, **prepare("-", output, poster, ffmpeg, ffprobe, raw=True, preset=PRESET, frames=frames)}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--effect", required=True, choices=EFFECTS)
    parser.add_argument("--image", required=True, action="append", type=Path,
                        help="窗景换色依次传两次；其余动效传一次")
    parser.add_argument("--out", required=True, type=Path)
    parser.add_argument("--poster", required=True, type=Path)
    parser.add_argument("--ffmpeg")
    parser.add_argument("--ffprobe")
    args = parser.parse_args()
    try:
        cv2.setNumThreads(2)
        encoder = binary("ffmpeg", args.ffmpeg)
        probe = binary("ffprobe", args.ffprobe, encoder)
        emit(render(args.effect, args.image, args.out, args.poster, encoder, probe))
    except (OSError, KeyError, IndexError, ValueError, ZeroDivisionError, subprocess.TimeoutExpired, cv2.error) as exc:
        parser.exit(2, f"无法生成高刷动效：{exc}\n")


if __name__ == "__main__":
    main()
