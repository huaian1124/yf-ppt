"""原生联动的几何量与时长试排。数值是排版建议，不代表播放器实测速度。"""
import math


def change(old, new, width, height):
    """中心和四边按画幅归一，另计原地放大、短弧旋转与原图裁切。"""
    dx = (new.left - old.left + (new.width - old.width) / 2) / width
    dy = (new.top - old.top + (new.height - old.height) / 2) / height
    reach = max(abs(dx) + abs(new.width - old.width) / (2 * width),
                abs(dy) + abs(new.height - old.height) / (2 * height))
    scale = max(max(a, b) / max(1, min(a, b)) for a, b in
                ((old.width, new.width), (old.height, new.height)))
    turn = abs((old.rotation - new.rotation + 180) % 360 - 180)
    crop = max(abs(getattr(old, key, 0) - getattr(new, key, 0))
               for key in ("crop_left", "crop_right", "crop_top", "crop_bottom"))
    return dx, dy, reach, max(1, scale), turn, crop


def duration(reach, scale, turn, crop, base=900):
    """同一画面取最显著变化，避免把多个同时开始的动作时长累加。"""
    load = max(reach, math.log2(scale) / 4, turn / 360, crop * .6)
    if not load:
        return base
    return 10 * round((base - 80 + min(570, 1200 * load)) / 10)
