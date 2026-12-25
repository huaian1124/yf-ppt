"""首稿跨页转场检测与 Morph 主体运动几何审计规则（由 verify_first_draft 拆出）。"""
from __future__ import annotations

from pathlib import Path
import sys
from typing import Any

try:
    from pptx.enum.shapes import MSO_SHAPE_TYPE
except ImportError:  # pragma: no cover - python -S 纯标准库路由兼容
    MSO_SHAPE_TYPE = None

_SCRIPT_DIR = Path(__file__).resolve().parent
_ENGINE = _SCRIPT_DIR.parent / "engine" / "scripts"
if str(_ENGINE) not in sys.path:
    sys.path.append(str(_ENGINE))
try:
    from morph_geometry import change, duration
except ImportError:  # pragma: no cover
    change = duration = None


def _hex_is_dark(raw: Any) -> bool | None:
    """判断 6 位/3 位十六进制背景是否为深色极性（纯标准库，兼容 python -S）。"""
    s = str(raw or "").strip().lstrip("#")
    if len(s) == 3:
        s = "".join(c * 2 for c in s)
    if len(s) != 6:
        return None
    try:
        r, g, b = int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16)
    except ValueError:
        return None
    return (0.2126 * r + 0.7152 * g + 0.0722 * b) / 255.0 < 0.45


def plan_morph_fade_rhythm(
    slides_meta: list[dict[str, Any]],
    *,
    motion: str = "cinematic",
    max_morph_run: int = 4,
    fade_dur_ms: int = 680,
    finale_fade_dur_ms: int = 760,
) -> list[dict[str, Any]]:
    """为多页演示规划「平滑 × 零黑闪纯淡入淡出」呼吸节奏（纯标准库，不覆盖显式 transition）。

    规则：
    - 第 1 页保持 `none`；
    - 主题簇内默认使用 `morph`（平滑主体运镜）；
    - 在以下呼吸节点自动插入 `fade`（对应 OOXML `<p:fade thruBlk="0"/>`，零黑闪交叉淡化）：
      1) 相邻页明暗底色极性反转（dark ↔ light）且当前页非首个暗幕跃迁或已连续平滑 >= 2 页；
      2) 角色为 `manifesto` / `divider` / `statement` / `finale` / `finale_decision` 的章节休止与收官页；
      3) 连续 `morph` 达到 `max_morph_run`（默认 4）次时主动插入一次淡入淡出呼吸；
    - 若整稿 <= 3 页或用户显式指定了 `transition`（非空且非 `"auto"`），严格尊重原设置。
    """
    if not isinstance(slides_meta, list) or not slides_meta:
        return []
    preset = str(motion or "cinematic").strip().lower()
    total = len(slides_meta)
    if preset == "none":
        return [{"transition": "none", "transition_dur": None, "reason": "static"} for _ in slides_meta]

    breath_roles = {"manifesto", "statement", "divider", "finale", "finale_decision"}
    limit = max(2, int(max_morph_run))
    plan: list[dict[str, Any]] = []
    morph_streak = 0
    char_morph_used = 0
    prev_dark: bool | None = None

    for idx, entry in enumerate(slides_meta):
        meta = entry if isinstance(entry, dict) else {}
        cur_dark = meta.get("is_dark")
        if not isinstance(cur_dark, bool):
            pol = str(meta.get("polarity") or "").strip().lower()
            if pol in ("dark", "light"):
                cur_dark = pol == "dark"
            else:
                cur_dark = _hex_is_dark(meta.get("bg"))

        explicit_raw = str(meta.get("transition") or "").strip().lower()
        explicit_dur = meta.get("transition_dur")
        role = str(meta.get("role") or "").strip().lower()
        recipe = str(meta.get("recipe") or "").strip().lower()
        title_clean = "".join(ch for ch in str(meta.get("title") or "") if not ch.isspace())
        is_short_kinetic_title = 2 <= len(title_clean) <= 6

        if idx == 0:
            chosen = explicit_raw if explicit_raw and explicit_raw != "auto" else "none"
            plan.append({"transition": chosen, "transition_dur": explicit_dur, "reason": "cover"})
            prev_dark = cur_dark
            continue

        if explicit_raw and explicit_raw != "auto":
            chosen = explicit_raw
            reason = "explicit"
            dur = explicit_dur
        else:
            is_last = idx == total - 1
            pol_flip = prev_dark is not None and cur_dark is not None and prev_dark != cur_dark
            is_breath_role = role in breath_roles or recipe == "finale-fade"
            if total >= 4 and is_last and (is_breath_role or morph_streak >= 1):
                chosen = "fade"
                dur = finale_fade_dur_ms
                reason = "finale-breath"
            elif total >= 5 and pol_flip and morph_streak >= 2:
                chosen = "fade"
                dur = fade_dur_ms
                reason = "polarity-breath"
            elif (
                (recipe == "kinetic-type-manifesto" or bool(meta.get("kinetic_chars")))
                and is_short_kinetic_title
                and char_morph_used < 1
            ):
                # 严控飞字克制底线：仅 2–6 字短标题且全稿最多 1 次自动触发 morph-char，长句自动走稳重淡入或整体平滑
                chosen = "morph-char"
                dur = explicit_dur or 1040
                reason = "kinetic-char-morph"
            elif total >= 5 and is_breath_role and morph_streak >= 2:
                chosen = "fade"
                dur = fade_dur_ms
                reason = "chapter-breath"
            elif total >= 6 and morph_streak >= limit:
                chosen = "fade"
                dur = fade_dur_ms
                reason = "streak-breath"
            else:
                chosen = "morph"
                dur = explicit_dur
                reason = "morph-cluster"

        if chosen == "morph-char":
            char_morph_used += 1
        morph_streak = morph_streak + 1 if chosen in ("morph", "morph-char", "morph-word") else 0
        plan.append({"transition": chosen, "transition_dur": dur, "reason": reason})
        prev_dark = cur_dark

    return plan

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
    fade_pages = []
    char_morph_pages = []
    streak = longest_photo = 0
    morph_run = longest_morph_run = 0
    styles = []

    def advise(code, message):
        issues.append(message)
        flag(code, message)

    for pair in pairs:
        trans = str(pair.get("transition") or "")
        if trans == "fade":
            fade_pages.append(pair["to"])
            morph_run = 0
        elif trans in ("morph", "morph-char", "morph-word"):
            if trans in ("morph-char", "morph-word"):
                char_morph_pages.append(pair["to"])
            morph_run += 1
            longest_morph_run = max(longest_morph_run, morph_run)
        else:
            morph_run = 0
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
    if longest_morph_run >= 5 and not fade_pages and len(pairs) >= 5:
        issues.append(
            f"全稿连续 {longest_morph_run} 次平滑且缺少淡入淡出呼吸停顿，"
            "建议在明暗极性反转、章节金句或尾页插入纯交叉淡化（fade, thruBlk=0）拉开节奏。"
        )
    if len(char_morph_pages) >= 2:
        issues.append(
            f"全稿在 {char_morph_pages} 页多次使用按字符飞组（morph-char），字飞过多易显凌乱；"
            "建议全稿最多保留 1 处 2–6 字极简短词飞组，其余改为整体平移（morph）或 0 黑闪淡入淡出（fade）。"
        )
    return {"advice": issues, "longest_picture_swap_run": longest,
            "picture_motion_pages": photo_pages, "longest_picture_run": longest_photo,
            "fade_breath_pages": fade_pages, "char_morph_pages": char_morph_pages,
            "longest_morph_run": longest_morph_run,
            "turns": styles,
            "picture_swaps": sum(bool(p["focus"] and p["focus"]["action"] == "换图") for p in pairs)}


def moves(old, new, width, height):
    return _anchor_metrics(old, new, width, height) is not None


def _detect_transition(slide_el) -> str:
    c_sld = slide_el.find("p:cSld", NS)
    if c_sld is not None and (c_sld.get("name") or "").startswith("yf-crossfade"):
        return "fade"
    for m in slide_el.findall("mc:AlternateContent/mc:Choice/p:transition/p159:morph", NS):
        opt = (m.get("option") or "byObject").strip()
        if opt == "byChar":
            return "morph-char"
        if opt == "byWord":
            return "morph-word"
        if opt == "byObject":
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
