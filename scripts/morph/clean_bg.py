"""从未遮挡的像素拟合四阶渐变，并修复指定背景区域。"""
from __future__ import annotations

import argparse
from pathlib import Path

import numpy as np
from PIL import Image, ImageFilter

from common import emit, json_in, protect_output


def region_weights(width, height, regions):
    if not isinstance(regions, list) or not regions:
        raise ValueError("区域清单必须包含至少一个矩形或椭圆。")
    x = np.arange(width, dtype=np.float32)[None, :]
    y = np.arange(height, dtype=np.float32)[:, None]
    weights = np.zeros((height, width), dtype=np.float32)
    for region in regions:
        if isinstance(region, list):
            region = {"rect": region}
        if not isinstance(region, dict) or len(region) != 1:
            raise ValueError("每项区域只接受 rect 或 ellipse。")
        kind, coords = next(iter(region.items()))
        if not isinstance(coords, list) or len(coords) != 4 or not np.isfinite(coords).all():
            raise ValueError("区域必须包含四个有限坐标。")
        a, b, c, d = coords
        if min(c, d) <= 0:
            raise ValueError("区域宽高或半径必须为正。")
        if kind == "rect":
            dx = np.maximum(np.maximum(a - x, x - (a + c)), 0)
            dy = np.maximum(np.maximum(b - y, y - (b + d)), 0)
            patch = 1 - np.hypot(dx, dy) / 120
        elif kind == "ellipse":
            patch = (1.15 - np.hypot((x - a) / c, (y - b) / d)) / .15
        else:
            raise ValueError(f"未知区域类型：{kind}")
        np.maximum(weights, np.clip(patch, 0, 1), out=weights)
    if not weights.any():
        raise ValueError("清理区域与图片没有交集。")
    return weights


def fit_background(source, weights):
    height, width = source.shape[:2]
    x = np.linspace(-1, 1, width, dtype=np.float32)
    y = np.linspace(-1, 1, height, dtype=np.float32)
    rows, cols = np.nonzero(weights[::8, ::8] == 0)
    rows, cols = 8 * rows, 8 * cols
    powers = [(i, j) for i in range(5) for j in range(5 - i)]
    design = np.column_stack([x[cols] ** i * y[rows] ** j for i, j in powers])
    coeffs, _, rank, _ = np.linalg.lstsq(design, source[rows, cols], rcond=None)
    if rank < len(powers):
        raise ValueError("区域外的样本不足以拟合四阶背景，请缩小清理区域。")
    fitted = np.zeros_like(source)
    for (i, j), coeff in zip(powers, coeffs):
        term = y[:, None] ** j * x[None, :] ** i
        fitted += term[:, :, None] * coeff
    return fitted


def tight_weights(source, fitted, weights, threshold):
    if not 0 <= threshold <= 255:
        raise ValueError("残差阈值必须介于 0 和 255。")
    mask = (np.max(np.abs(source - fitted), axis=2) > threshold) & (weights > 0)
    for axis, padding in ((0, ((31, 31), (0, 0))), (1, ((0, 0), (31, 31)))):
        mask = np.lib.stride_tricks.sliding_window_view(np.pad(mask, padding), 63, axis=axis).any(axis=-1)
    feather = Image.fromarray(mask.astype("uint8") * 255).filter(ImageFilter.GaussianBlur(16))
    return np.minimum(weights, np.asarray(feather, dtype=np.float32) / 255)


def main(tight=False):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--in", type=Path, dest="source", required=True)
    parser.add_argument("--regions", type=Path, required=True, help="矩形或椭圆坐标的 JSON 清单")
    parser.add_argument("--out", type=Path, required=True)
    if tight:
        parser.add_argument("--threshold", type=float, default=18, help="原图与拟合图的最大通道差阈值")
    args = parser.parse_args()
    try:
        protect_output(args.out, args.source, args.regions)
        with Image.open(args.source) as original:
            source = np.asarray(original.convert("RGB"), dtype=np.float32)
        weights = region_weights(source.shape[1], source.shape[0], json_in(args.regions))
        fitted = fit_background(source, weights)
        if tight:
            weights = tight_weights(source, fitted, weights, args.threshold)
        noise = np.random.default_rng(0).normal(0, .6, source.shape[:2]).astype("float32")
        mixed = source + weights[:, :, None] * (fitted - source + noise[:, :, None])
        args.out.parent.mkdir(parents=True, exist_ok=True)
        Image.fromarray(np.clip(np.rint(mixed), 0, 255).astype("uint8")).save(args.out)
        emit({"output": str(args.out), "mode": "tight" if tight else "area"})
    except (OSError, TypeError, ValueError, np.linalg.LinAlgError) as err:
        parser.exit(2, f"背景清理失败：{err}\n")


if __name__ == "__main__":
    main()
