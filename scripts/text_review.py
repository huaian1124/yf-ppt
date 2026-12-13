"""中文首稿的标题、阅读顺序、底板与可见性检查。"""
from __future__ import annotations

import re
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


def check_region(index, leaves, width, height, bg, timed, issues, pending):
    """只把有完整证据的实色覆盖当成错误，保留透明层和图片背景供成图复核。"""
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
        elif solid and not timed:
            issues.append(f"{name} 正文被 {obj.name} 的不透明底板完整盖住")
        elif full:
            pending.add(f"{name} 有上层对象，请看成图")
    if complex_base:
        pending.add("渐变、照片、主题色或局部底板需核对成图")
    return color
