"""批量校正局部底色或从对齐的旧背景提取透明主体。"""
from __future__ import annotations

import argparse
from pathlib import Path

import numpy as np
from PIL import Image

from common import emit, json_in, protect_output


def rgb(path):
    with Image.open(path) as image:
        return image.convert("RGB")


def patch_of(ref, base, size):
    ref = {"path": ref} if isinstance(ref, str) else ref
    path = base / ref["path"]
    patch = rgb(path)
    if "xy" in ref:
        x, y = ref["xy"]
        w, h = size
        if x < 0 or y < 0 or x + w > patch.width or y + h > patch.height:
            raise ValueError(f"背景坐标超出图片范围：{path}")
        patch = patch.crop((x, y, x + w, y + h))
    if patch.size != size:
        raise ValueError(f"背景与素材尺寸不同，需要裁到同一位置：{path}")
    return np.asarray(patch, dtype=np.float32), path


def prepare_jobs(jobs, config):
    if not isinstance(jobs, list) or not jobs:
        raise ValueError("图片映射必须是非空任务数组。")
    base = config.parent
    inputs = [config]
    outputs = {}
    for job in jobs:
        src, out = (base / job[key] for key in ("src", "out"))
        image = rgb(src)
        source = np.asarray(image, dtype=np.float32)
        old, old_path = patch_of(job["old_bg"], base, image.size)
        inputs.extend((src, old_path))
        if job["mode"] == "correction":
            new, new_path = patch_of(job["new_bg"], base, image.size)
            inputs.append(new_path)
            result = source + new - old
        elif job["mode"] == "cutout":
            alpha = np.clip((np.max(np.abs(source - old), axis=2, keepdims=True) - 5) / 22, 0, 1)
            foreground = (source - (1 - alpha) * old) / np.maximum(alpha, .02)
            result = np.concatenate((foreground, 255 * alpha), axis=2)
        else:
            raise ValueError(f"未知图片任务：{job['mode']}")
        if out.resolve() in outputs:
            raise ValueError(f"图片任务的输出重名：{out}")
        outputs[out.resolve()] = Image.fromarray(np.rint(np.clip(result, 0, 255)).astype("uint8"))
    for out in outputs:
        protect_output(out, *inputs)
    for out, image in outputs.items():
        out.parent.mkdir(parents=True, exist_ok=True)
        image.save(out, format="PNG")
    return {"outputs": [str(path) for path in outputs]}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--config", type=Path, required=True)
    args = parser.parse_args()
    try:
        emit(prepare_jobs(json_in(args.config), args.config))
    except (OSError, KeyError, TypeError, ValueError) as err:
        parser.exit(2, f"图片预处理失败：{err}\n")


if __name__ == "__main__":
    main()
