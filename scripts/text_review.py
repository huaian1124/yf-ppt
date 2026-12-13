"""中文首稿的标题、阅读顺序、底板与可见性检查。"""
from __future__ import annotations

import re
from chart_delivery import _MEASURE, _readings
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.oxml.xmlchemy import OxmlElement

LIMIT = re.compile(r"暂停|停用|不开放|闭馆|仅[含限计有供]|不含|未[含计核]|缺测|除外|不得|禁止|样本|截止|限时|已售罄|售罄|[％%]|(?:\d|\.)\s*(?:元|人|时|天|席|组|件|万|例|次|分|℃)")
NUMBER = re.compile(r"^(?:余座|估算|小计|合计)?[\d\s.,:%％¥￥+\-→≈~—/万亿千百十元人席次小时名个组天年月日分秒件台份]+$")
PERIOD = re.compile(r"第\s*[一二三四五六七八九十\d]+\s*[周年月季]|\d{4}\s*年|\d+\s*月")
PUNCT = re.compile(r"[\n\v]\s*[，。！？、：；》」』）】”]|[（【《「『“]\s*[\n\v]|\d[ \t]*[\n\v][ \t]*(?:人|元|%|％|℃|小时|万元)")


def _title_placeholder(shape):
    return bool(shape._element.xpath("./p:nvSpPr/p:nvPr/p:ph[@type='title' or @type='ctrTitle']"))


def set_title(slide, title):
    """仅标记生成稿上唯一匹配的普通题名，不改变既有母版或跨页对象的类型。"""
    if not title or any(_title_placeholder(sh) for sh in slide.shapes):
        return
    matches = [sh for sh in slide.shapes if sh.has_text_frame
               and "".join(sh.text.split()) == "".join(title.split())]
    if len(matches) != 1 or matches[0].is_placeholder or matches[0].name.startswith("!!"):
        return
    sh = matches[0]
    if sh.shape_type != MSO_SHAPE_TYPE.TEXT_BOX:
        return
    prop = sh._element.xpath("./p:nvSpPr/p:nvPr")[0]
    ph = OxmlElement("p:ph")
    ph.set("type", "title")
    prop.insert(0, ph)


def headline_rank(shape, text, size, y):
    # 金额、时间和状态可以很大，但通常不承担标题。
    if _title_placeholder(shape):
        return 5, 0, size
    if shape.name.lower() in ("!!title", "!!headline", "!!question", "!!标题", "!!题名"):
        return 4, 0, size
    if NUMBER.fullmatch(text) or text in ("暂停", "停用", "关闭", "开放"):
        return 0, 0, size
    return (3 if size >= 22 else 2), -round(y * 10), size


def critical(text, in_margin):
    return bool(LIMIT.search(text) or (not in_margin and len(text) <= 2 and
                re.search(r"[\u4e00-\u9fff0-9]", text)))


def similar(a, b):
    """比较连续页的核心位置，允许加一行注释，避免人为分格的边界跳变。"""
    if not a or not b:
        return False
    small, big = sorted((a, b), key=len)
    if len(big) > len(small) + 1:
        return False
    remaining = list(big)
    for x, y, w, size in sorted(small):
        choices = [(abs(x-u)+abs(y-v), i) for i, (u, v, z, other) in enumerate(remaining)
                   if abs(x-u) <= .023 and abs(y-v) <= .023 and abs(w-z) <= .08
                   and abs(size-other) <= max(3, .20 * size)]
        if not choices:
            return False
        remaining.pop(min(choices)[1])
    return True


def _solid(shape):
    fills = shape._element.xpath("./p:spPr/a:solidFill/a:srgbClr")
    if len(fills) == 1 and len(fills[0]) == 0:
        return fills[0].get("val")
    return None


def _rect(shape):
    return not shape.rotation and bool(shape._element.xpath(
        "./p:spPr/a:prstGeom[@prst='rect'] | ./p:nvSpPr/p:cNvSpPr[@txBox='1']"))


def check_region(index, leaves, width, height, bg, timed, issues, pending, *, page: int = 0, risks: list | None = None, complex_bg=False):
    """只把有完整证据的实色覆盖当成错误，保留透明层和图片背景供成图复核，并记录结构化区域定位。"""
    shape, x, y, w, h = leaves[index]
    if w <= 0 or h <= 0 or shape.rotation or shape._element.xpath(
            "ancestor::p:grpSp/p:grpSpPr/a:xfrm[@rot or @flipV or @flipH]"):
        pending.add("非普通变换或未知边界")
        return None
    name = shape.name
    text = shape.text.strip()
    if x+w <= 0 or y+h <= 0 or x >= width or y >= height:
        if timed or name.startswith("!!"):
            pending.add(f"{name} 在画外，核对入场")
        else:
            issues.append(f"{name} 正文完全在画外")
        return None
    if min(x, y, width-x-w, height-y-h) < -12700:
        pending.add(f"{name} 文本框部分在画外")
    own = _solid(shape)
    painted = own or bool(shape._element.xpath(
        "./p:spPr/a:solidFill | ./p:spPr/a:gradFill | ./p:spPr/a:blipFill | ./p:spPr/a:pattFill"))
    color = own if painted else bg
    complex_base = bool(painted and not own)
    complex_reasons: list[str] = []
    if complex_base:
        complex_reasons.append("自身非纯色填充")
    for j, (obj, l, t, ow, oh) in enumerate(leaves):
        if j == index or x+w <= l or y+h <= t or l+ow <= x or t+oh <= y:
            continue
        if j < index and painted:
            continue
        full = l <= x and t <= y and l+ow >= x+w and t+oh >= y+h
        if j > index and obj.has_text_frame and obj.text.strip() and text != obj.text.strip() and (
                l, t, ow, oh) == (x, y, w, h):
            if not timed and _rect(obj) and _rect(shape):
                issues.append(f"{name} 与 {obj.name} 的两段不同文字完全同框")
            else:
                pending.add(f"{name} 与 {obj.name} 同框")
        if obj._element.xpath("./p:spPr/a:noFill") and obj.shape_type != MSO_SHAPE_TYPE.PICTURE:
            continue
        fill = _solid(obj)
        solid = full and fill and _rect(obj) and not obj._element.xpath(
            "ancestor::p:grpSp/p:grpSpPr/a:xfrm[@rot or @flipV or @flipH]")
        if j < index:
            color = fill if solid else None
            complex_base = not solid
            if not solid:
                if obj.shape_type == MSO_SHAPE_TYPE.PICTURE or obj._element.xpath("./p:spPr/a:blipFill"):
                    complex_reasons.append(f"压在图片 {obj.name} 上")
                elif obj._element.xpath("./p:spPr/a:gradFill"):
                    complex_reasons.append(f"压在渐变 {obj.name} 上")
                elif obj._element.xpath("./p:spPr/a:pattFill"):
                    complex_reasons.append(f"压在纹理 {obj.name} 上")
                else:
                    complex_reasons.append(f"压在透明或局部底板 {obj.name} 上")
        elif solid and not timed:
            issues.append(f"{name} 正文被 {obj.name} 的不透明底板完整盖住")
        elif full:
            pending.add(f"{name} 有上层对象，请看成图")
            complex_reasons.append(f"上层存在半透明或非矩形对象 {obj.name}")
    if complex_bg and not color and not complex_base:
        complex_base = True
        complex_reasons.append("页面背景为渐变、图片或主题色")
    if complex_base or complex_reasons:
        if complex_base:
            pending.add("渐变、照片、主题色或局部底板需核对成图")
        if risks is not None:
            bbox_pct = [
                round(x / max(1, width) * 100.0, 1),
                round(y / max(1, height) * 100.0, 1),
                round(w / max(1, width) * 100.0, 1),
                round(h / max(1, height) * 100.0, 1),
            ]
            reason_txt = "；".join(dict.fromkeys(complex_reasons)) or "渐变、照片、主题色或局部底板"
            risks.append({
                "page": page,
                "shape": name,
                "text": text[:40],
                "bbox_pct": bbox_pct,
                "reason": reason_txt,
                "status": "manual_review",
                "min_contrast": None,
                "suggestion": "静态 XML 无法还原真实像素底色，请查看成图局部对比；若有纹理干扰先移至纯净区域或局部裁剪，不编造对比度分数。",
            })
    return color


def _units(readings):
    return list(dict.fromkeys(u for _, u in readings if u))


def extract_units(text: str) -> list[str]:
    return _units(_readings(str(text or "")))


def _is_intentional_counter(shape) -> bool:
    if re.search(r"(?<![a-z])counter(?![a-z])", getattr(shape, "name", "") or "", re.I):
        return True
    prop = getattr(shape, "_element", None)
    descr = prop.xpath("./*/p:cNvPr/@descr") if prop is not None else []
    return any(re.search(r"\byf-counter=(1|true)\b", value, re.I) for value in descr)


def analyze_morph_pair_semantics(name: str, before, after) -> dict:
    """并排核对相邻页同名 Morph 对象的起点、终点文本与单位语义，识别单位错配与显式计数器。"""
    from_text = " ".join(before.text.split()) if getattr(before, "has_text_frame", False) else ""
    to_text = " ".join(after.text.split()) if getattr(after, "has_text_frame", False) else ""
    a, b = _readings(from_text), _readings(to_text)
    ua, ub = _units(a), _units(b)
    counter = _is_intentional_counter(before) or _is_intentional_counter(after)
    same_nums = [n for n, _ in a] == [n for n, _ in b]
    note = ""
    if from_text == to_text:
        kind = "consistent" if from_text else "visual_object"
    # 同一个年份不能掩盖后面的单位冲突。数字顺序不变时也要检查单位互换。
    elif (ua and ub and set(ua).isdisjoint(ub)) or (
        (same_nums or (len(a) == len(b) and set(ua) != set(ub)))
        and any(u and v and u != v for (_, u), (_, v) in zip(a, b))
    ):
        kind = "unit_mismatch"
        note = (f"{name} 同名联动但单位从「{'/'.join(ua)}」变为「{'/'.join(ub)}」"
                f"（{from_text[:24]} → {to_text[:24]}），请核对是否为同一主体")
    elif a and same_nums and _MEASURE.sub("", from_text).strip() == _MEASURE.sub("", to_text).strip():
        kind = "consistent"
    elif counter and a and b:
        kind = "counter_change"
        note = f"{name} 为显式计数器（{from_text[:24]} → {to_text[:24]}）"
    else:
        kind = "text_changed"
        note = f"{name} 文字发生变化（{from_text[:24]} → {to_text[:24]}），请核对主体是否一致"
    return {
        "anchor": name, "from_text": from_text, "to_text": to_text,
        "from_units": ua, "to_units": ub,
        "kind": kind, "intentional_counter": counter, "note": note,
    }
