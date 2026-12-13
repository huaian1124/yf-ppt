"""让离线网页与可编辑图表共用清单。纯网页路径只依赖标准库。"""
from __future__ import annotations

from decimal import Decimal, InvalidOperation
from html import escape, unescape
from html.parser import HTMLParser
import math
import re


def series_grid(spec):
    cats = spec["categories"]
    series = spec["series"]
    if not cats or not series:
        raise ValueError(f"图表 {spec['id']} 缺少类别或系列。")
    for row in series:
        values = row["values"]
        if len(values) != len(cats):
            raise ValueError(f"图表 {spec['id']} 的类别数和数据点数需要一致。")
        if any(x is not None and (type(x) not in (float, int) or not math.isfinite(x)) for x in values):
            raise ValueError(f"图表 {spec['id']} 只接受有限数值或 null 缺测。")
    return [[str(c) for c in cats], *[[str(s["name"]), *s["values"]] for s in series]]


def number(value, spec):
    if value is None:
        return "缺测"
    value = Decimal(str(value))
    fmt = str(spec.get("number_format", ""))
    if re.fullmatch(r"0(?:\.0+)?%", fmt):
        places = len(fmt[2:-1]) if "." in fmt else 0
        return f"{value:.{places}%}"
    return format(value.normalize(), "f")


def resolve_value(expr, charts):
    """零基系列与时点，可取单值或两个时点的差。"""
    m = re.fullmatch(r"([a-zA-Z0-9_-]+):(\d+):(\d+)(?:-(\d+))?", expr)
    if not m or m[1] not in charts:
        raise ValueError(f"图表读数引用无效：{expr}")
    spec = charts[m[1]]
    try:
        row = spec["series"][int(m[2])]["values"]
        value = row[int(m[3])]
        if m[4] is not None:
            other = row[int(m[4])]
            if value is None or other is None:
                raise ValueError(f"缺测值不能计算差额：{expr}")
            value = Decimal(str(value)) - Decimal(str(other))
    except IndexError as exc:
        raise ValueError(f"图表读数引用越界：{expr}") from exc
    return number(value, spec)


def _table(spec):
    w, h = spec["box"][2:]
    rows, cols = len(spec["series"]) + 1, len(spec["categories"]) + 1
    unit = spec.get("unit", "")
    title = spec.get("title") or "各系列读数"
    heading = f"系列（{unit}）" if unit else "系列"
    if min(w / cols, h / rows) < 28:
        raise ValueError(f"图表 {spec['id']} 空框太小，无法放下可读表格。请放大图框或提供网页图形。")
    size = max(28, min(40, int(h / rows * .55), int(w / cols * .28)))
    out = [f'<table data-yf-fallback="1" aria-label="{escape(str(title))}" '
           f'style="width:100%;height:100%;font-size:{size}px;line-height:1.15;'
           'color:inherit;table-layout:fixed;border-collapse:collapse;text-align:center">']
    lines = [[heading, *spec["categories"]]]
    lines.extend([s["name"], *[number(x, spec) for x in s["values"]]] for s in spec["series"])
    for i, row in enumerate(lines):
        out.append("<tr>")
        for j, value in enumerate(row):
            tag = "th" if not i or not j else "td"
            scope = ' scope="col"' if not i else (' scope="row"' if not j else "")
            out.append(f'<{tag}{scope} style="border-bottom:1px solid currentColor;'
                       f'padding:0 .12em;vertical-align:middle">{escape(str(value))}</{tag}>')
        out.append("</tr>")
    return "".join(out) + "</table>"


def _check_cells(body, spec, label):
    # 只比较结构明确的横表和简单单系列读数。作者自绘图另查成图。
    def text(x):
        return unescape(re.sub(r"<[^>]*>", "", x)).strip()
    rows = [re.findall(r"<t[hd]\b[^>]*>(.*?)</t[hd]\s*>", row, re.I | re.S)
            for row in re.findall(r"<tr\b[^>]*>(.*?)</tr\s*>", body, re.I | re.S)]
    if rows and len(rows) == len(spec["series"]) + 1 and all(
            len(row) == len(spec["categories"]) + 1 for row in rows):
        if [text(v) for v in rows[0][1:]] != [str(c) for c in spec["categories"]]:
            raise ValueError(f"{label} 网页表格的分类或顺序不一致。")
        for row, series in zip(rows[1:], spec["series"]):
            if text(row[0]) != str(series["name"]):
                raise ValueError(f"{label} 网页系列名称不一致。")
            for item, value in zip(row[1:], series["values"]):
                actual = text(item)
                if actual == number(value, spec) or (value is None and actual in ("—", "", "未记录")):
                    continue
                try:
                    if value is not None and Decimal(actual.replace(",", "")) == Decimal(str(value)):
                        continue
                except InvalidOperation:
                    pass
                raise ValueError(f"{label} 网页表格读数 {actual} 与清单 {value} 不一致。")
    elif "<" not in body and len(spec["series"]) == 1:
        row = spec["series"][0]
        if text(body).startswith(str(row["name"])):
            raw = text(body)[len(str(row["name"])):].strip(" ：:")
            if re.fullmatch(r"[-+0-9.、,，%\s]+", raw) and raw:
                vals = re.split(r"[、，,\s]+", raw)
                if vals != [number(v, spec) for v in row["values"]]:
                    raise ValueError(f"{label} 网页读数与清单不一致。")


class _Slots(HTMLParser):
    """记录标记在源文件中的区间。保留作者的 CSS、SVG、脚本及其他字节。"""
    def __init__(self, source):
        super().__init__(convert_charrefs=False)
        self.lines = [0] + [m.end() for m in re.finditer("\n", source)]
        self.page = self.count = 0
        self.stack = []
        self.slots = []

    def source_pos(self):
        line, col = self.getpos()
        return self.lines[line - 1] + col

    def handle_starttag(self, tag, attrs):
        if tag in ("br", "img", "input", "link", "meta", "hr", "base", "source", "area",
                   "col", "embed", "param", "track", "wbr"):
            return
        a = dict(attrs)
        previous = self.page
        if "slide" in (a.get("class") or "").split() or (tag == "section" and "data-slide" in a):
            self.count += 1
            self.page = self.count
        slot = None
        if "data-yf-native-chart" in a or "data-yf-value" in a:
            slot = (self.page, a, self.source_pos() + len(self.get_starttag_text()))
        self.stack.append((tag, previous, slot))

    def handle_startendtag(self, tag, attrs):
        if any(k in ("data-yf-native-chart", "data-yf-value") for k, _ in attrs):
            raise ValueError("图框和数据标注需使用成对的起止标签。")

    def handle_endtag(self, tag):
        i = len(self.stack) - 1
        while i >= 0 and self.stack[i][0] != tag:
            i -= 1
        if i < 0:
            return
        if any(s[2] for s in self.stack[i+1:]):
            raise ValueError("图框或数据标注标签未闭合。")
        _, self.page, slot = self.stack[i]
        del self.stack[i:]
        if slot:
            self.slots.append((*slot, self.source_pos()))


def prepare_charts(source, meta):
    """返回临时源码与待核对的正文引用。绝不改写原始分片。"""
    charts = {}
    pages = {}
    for page, slide in enumerate(meta["slides"], 1):
        for spec in slide.get("charts", []):
            key = spec["id"]
            if not isinstance(key, str) or not re.fullmatch("[A-Za-z0-9_-]+", key) or key in charts:
                raise ValueError(f"图表需要唯一 ID：{key}")
            box = spec["box"]
            if len(box) != 4 or not all(type(x) in (int, float) and math.isfinite(x) for x in box) or min(box[:2]) < 0 or min(box[2:]) <= 0:
                raise ValueError(f"图表边界无效：{key}")
            series_grid(spec)
            charts[key], pages[key] = spec, page
    if not charts and "data-yf-native-chart" not in source.lower() and "data-yf-value" not in source.lower():
        return source, []
    parser = _Slots(source)
    parser.feed(source)
    parser.close()
    if any(s[2] for s in parser.stack):
        raise ValueError("有图框或数据标注未闭合。")
    found, changes, bindings = set(), [], []
    end = 0
    for page, attrs, left, right in sorted(parser.slots, key=lambda s: s[2]):
        if left < end:
            raise ValueError("图框与数据引用不能嵌套。")
        end = right
        page = page or (1 if not parser.count and len(meta["slides"]) == 1 else 0)
        body = source[left:right]
        if "data-yf-value" in attrs:
            expr = attrs["data-yf-value"] or ""
            if not page or "data-yf-native-chart" in attrs or "<" in body:
                raise ValueError(f"数据引用请放在页内独立的纯文本元素上：{expr}")
            val = resolve_value(expr, charts)
            if not body.strip():
                body = "{value}"
            if body.count("{value}") != 1:
                raise ValueError(f"数据引用 {expr} 需要一个 {{value}} 占位符。")
            new = body.replace("{value}", val)
            changes.append((left, right, new))
            bindings.append((page, expr, unescape(body).strip(), unescape(new).strip(), attrs.get("data-morph-id")))
            continue
        key = attrs["data-yf-native-chart"]
        label = f"第 {page} 页图表 {key}"
        if key in found or pages.get(key) != page:
            raise ValueError(f"{label} 重复、错页或未登记，清单所属页 {pages.get(key)}。")
        found.add(key)
        spec = charts[key]
        style = dict((k.strip().lower(), v.strip().lower().replace("!important", "").strip())
                     for part in (attrs.get("style") or "").split(";") if ":" in part
                     for k, v in [part.split(":", 1)])
        if ("hidden" in attrs or style.get("display") == "none" or style.get("visibility") == "hidden"
                or style.get("opacity") in ("0", "0.0")):
            raise ValueError(f"{label} 网页图框不可见。")
        if spec.get("web_layout") != "independent":
            for prop, expected in zip(("left", "top", "width", "height"), spec["box"]):
                val = style.get(prop, "")
                if re.fullmatch(r"-?\d+(?:\.\d+)?px|0", val) and abs(float(val.removesuffix("px")) - expected) > 2:
                    raise ValueError(f"{label} 的 {prop} 为 {val}，清单为 {expected}px。独立布局请标明 web_layout。")
        if not re.sub(r"<!--.*?-->", "", body, flags=re.S).strip():
            changes.append((left, right, _table(spec)))
        else:
            _check_cells(body, spec, label)
    if missing := charts.keys() - found:
        raise ValueError("网页缺少图框：" + "、".join(f"P{pages[k]} {k}" for k in sorted(missing)))
    chunks, start = [], 0
    for a, b, value in changes:
        chunks.extend((source[start:a], value))
        start = b
    chunks.append(source[start:])
    return "".join(chunks), bindings
