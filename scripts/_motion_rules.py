"""首稿跨页转场检测与 Morph 主体运动几何审计规则（由 verify_first_draft 拆出）。"""
from __future__ import annotations

from pathlib import Path
import sys

from pptx.enum.shapes import MSO_SHAPE_TYPE

_SCRIPT_DIR = Path(__file__).resolve().parent
_ENGINE = _SCRIPT_DIR.parent / "engine" / "scripts"
if str(_ENGINE) not in sys.path:
    sys.path.append(str(_ENGINE))
from morph_geometry import change, duration

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "p14": "http://schemas.microsoft.com/office/powerpoint/2010/main",
    "p159": "http://schemas.microsoft.com/office/powerpoint/2015/09/main",
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
}


def hidden(shape):
    return bool(shape._element.xpath("./*/p:cNvPr[@hidden='1' or @hidden='true']"))



def _anchor_metrics(old, new, width, height):
    """计算同名对象相邻页的运动特征与主角显著度。"""
    if old.shape_type != new.shape_type or old.has_chart or new.has_chart:
        return None

    def visible(shape):
        return (not hidden(shape) and shape.left < width and shape.top < height
                and shape.left + shape.width > 0 and shape.top + shape.height > 0
                and shape.width > 0 and shape.height > 0)

    if not (visible(old) or visible(new)):
        return None
    xshift = max(abs(old.left - new.left), abs(old.width - new.width)) * 1920 / width
    yshift = max(abs(old.top - new.top), abs(old.height - new.height)) * 1080 / height
    dx, dy, reach, scale_ratio, turn, crop = change(old, new, width, height)
    moved = max(xshift, yshift) >= 3 or turn >= 0.5 or crop >= 0.003
    if not moved:
        return None

    canvas_area = max(1, width * height)
    area_ratio = max(old.width * old.height, new.width * new.height) / canvas_area
    aspect_old = old.width / max(1, old.height)
    aspect_new = new.width / max(1, new.height)
    is_thin_rail = area_ratio < 0.006 or min(max(aspect_old, 1 / max(0.001, aspect_old)),
                                             max(aspect_new, 1 / max(0.001, aspect_new))) > 14
    aspect_change = max(aspect_old, aspect_new) / max(0.001, min(aspect_old, aspect_new))
    is_hero = (not is_thin_rail) and (area_ratio >= 0.015 or turn >= 15.0 or scale_ratio >= 1.15 or aspect_change >= 1.25)
    direction = ("右" if dx > 0 else "左") if abs(dx) > abs(dy) else ("下" if dy > 0 else "上")
    if max(abs(dx), abs(dy)) < .025:
        direction = "原位"
    kind = "图片" if old.shape_type == MSO_SHAPE_TYPE.PICTURE else (
        "文字" if old.has_text_frame and old.text.strip() else "形状")
    swapped = kind == "图片" and old._element.xpath("./p:blipFill/a:blip/@r:embed") and (
        new._element.xpath("./p:blipFill/a:blip/@r:embed") and old.image.sha1 != new.image.sha1)
    # 固定画窗交叠两张不同图片，裁剪百分比不可比。实际运动需另有主对象。
    if swapped and max(xshift, yshift) < 3 and turn < .5:
        return None
    size_change = "放大" if new.width*new.height > old.width*old.height else "收拢"
    travel = max(abs(dx), abs(dy))
    action = ("换图" if swapped else "旋转" if turn >= 10 else
              "移位" if travel >= .2 and (kind != "图片" or scale_ratio < 1.15) else
              "取景" if crop >= .03 and scale_ratio < 1.8 else
              size_change if scale_ratio >= 1.15 else "移位")
    return {"moved": True, "hero": is_hero, "rotated": turn >= 10.0, "reshaped": aspect_change >= 1.25,
            "kind": kind, "action": action, "direction": direction, "travel": round(travel, 3),
            "size_ratio": round(scale_ratio, 2), "area": round(area_ratio, 4),
            "edge_travel": round(reach, 3), "crop_delta": round(crop, 3),
            "suggested_ms": duration(reach, scale_ratio, turn, crop)}


def _motion_review(pairs, flag):
    """逐段复核画面主动作。改名、换方向或只改时长不应掩盖连续换图。"""
    longest = swaps = repeats = 0
    previous = None
    issues = []
    photo_pages = []
    streak = longest_photo = 0
    styles = []

    def advise(code, message):
        issues.append(message)
        flag(code, message)

    for pair in pairs:
        m = pair["focus"]
        # 列入全部具名运动图片，避免大画框或同一张图的裁剪掩盖重复搬图。
        moving_pictures = pair["moving_pictures"]
        if moving_pictures:
            photo_pages.append(pair["to"])
        streak = streak + 1 if moving_pictures else 0
        longest_photo = max(longest_photo, streak)
        styles.extend(pair["turns"])
        if m:
            reasons = []
            travel = max(a["travel"] for a in pair["movement"])
            scale = max(a["size_ratio"] for a in pair["movement"])
            if travel > .25:
                reasons.append(f"中心跨幅 {travel:.0%}，让阅读落点留在同侧")
            if scale > 1.65:
                reasons.append(f"尺寸比 {scale:.2f}，缩小前后景别差")
            if pair["polarity_change"] and (travel >= .08 or scale >= 1.25 or m["area"] >= .25):
                reasons.append("底色明暗反转，保留稳定图层或先用中间色过渡")
            planned = max(a["suggested_ms"] for a in pair["movement"])
            actual = pair["duration_ms"]
            if actual is not None and actual < planned * .78:
                reasons.append(f"时长 {actual} ms，按现有路径试排 {planned} ms")
            if reasons:
                # 章节与舞台允许刻意的长距离切换，几何建议单列，不能据此判为排版缺陷。
                issues.append(f"第 {pair['from']}→{pair['to']} 页 " + "。".join(reasons) + "。")
        swap = m and m["action"] == "换图"
        swaps = swaps + 1 if swap else 0
        longest = max(longest, swaps)
        key = (m["kind"], m["action"], m["direction"]) if m else None
        repeats = repeats + 1 if key and key == previous else 1
        previous = key
        if swaps == 3:
            advise("repeated-picture-swap", f"到第 {pair['to']} 页连续三次用不同图片作主联动。核对是否同一实物，"
                 "换作品时让题句、画框或读数接续，同图细看用原图裁剪。")
        if repeats == 4 and not swap:
            advise("repeated-motion", f"到第 {pair['to']} 页连续四次同类动作（{'、'.join(key)}）。"
                 "同类对照可保留，否则在段落交界改换观察对象。")
    if longest_photo >= 2 or len(photo_pages) > max(1, len(pairs)//5):
        issues.append(f"图片移动或变焦进入第 {photo_pages} 页，最长连续 {longest_photo} 次。"
                      "回看相邻两次，优先改为文字、分栏、翻叶或遮幕接续。")
    return {"advice": issues, "longest_picture_swap_run": longest,
            "picture_motion_pages": photo_pages, "longest_picture_run": longest_photo,
            "turns": styles,
            "picture_swaps": sum(bool(p["focus"] and p["focus"]["action"] == "换图") for p in pairs)}


def moves(old, new, width, height):
    return _anchor_metrics(old, new, width, height) is not None


def _detect_transition(slide_el) -> str:
    if any(m.get("option", "byObject") == "byObject"
           for m in slide_el.findall("mc:AlternateContent/mc:Choice/p:transition/p159:morph", NS)):
        return "morph"
    if slide_el.findall("mc:AlternateContent/mc:Choice/p:transition/p14:prism", NS):
        return "prism"
    trans = slide_el.find("p:transition", NS)
    if trans is not None:
        for child in trans:
            tag = child.tag.rsplit("}", 1)[-1]
            if tag in ("push", "wipe", "zoom", "fade", "blinds"):
                return tag
    return "none"
