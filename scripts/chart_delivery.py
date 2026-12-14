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
    chart_states = spec.get("states")
    if chart_states is not None and (not isinstance(chart_states, list) or len(chart_states) != len(cats)):
        raise ValueError(f"图表 {spec['id']} 的 states 长度需与类别数一致。")
    for row in series:
        values = row["values"]
        if len(values) != len(cats):
            raise ValueError(f"图表 {spec['id']} 的类别数和数据点数需要一致。")
        if any(x is not None and (type(x) not in (float, int) or not math.isfinite(x)) for x in values):
            raise ValueError(f"图表 {spec['id']} 只接受有限数值或 null 缺测。")
        states = row.get("states")
        if states is not None and (not isinstance(states, list) or len(states) != len(cats)):
            raise ValueError(f"图表 {spec['id']} 系列 {row['name']} 的 states 长度需与类别数一致。")
    return [[str(c) for c in cats], *[[str(s["name"]), *s["values"]] for s in series]]


def _norm_state(raw) -> str:
    txt = str(raw or "").strip().lower()
    if txt in ("closed", "闭馆", "停用", "暂停", "不开放", "paused", "unavailable"):
        return "closed"
    if txt in ("missing", "缺测", "未记录", "暂无", "unknown"):
        return "missing"
    if txt in ("empty", "zero", "空厅"):
        return "empty"
    if txt in ("active", "normal", "ok"):
        return "active"
    return txt


def chart_data(spec):
    """清单独立投影。闭馆或缺测可以用 0 占位，但不把占位符写入原生数据。"""
    series_grid(spec)
    if not spec.get("states") and not any(row.get("states") for row in spec["series"]):
        return spec
    default = spec.get("states") or [""] * len(spec["categories"])
    rows = []
    for row in spec["series"]:
        states = [_norm_state(x or y) for x, y in zip(row.get("states") or default, default)]
        vals = list(row["values"])
        for i, state in enumerate(states):
            if state in ("missing", "closed"):
                if vals[i] not in (None, 0):
                    raise ValueError(f"图表 {spec['id']} 的 {state} 状态与数值 {vals[i]} 冲突。")
                vals[i] = None
            elif (state == "empty" and vals[i] != 0) or (state == "active" and vals[i] is None):
                raise ValueError(f"图表 {spec['id']} 的 {state} 状态与数值 {vals[i]} 冲突。")
        rows.append(dict(row, states=states, values=vals))
    return dict(spec, series=rows)


def chart_snapshot(meta, *, prepared=None, review_texts: dict[str, str] | None = None) -> dict:
    charts = {}
    for page, slide in enumerate(meta.get("slides") or [], 1):
        for spec in slide.get("charts") or []:
            data = prepared[spec["id"]] if prepared is not None else chart_data(spec)
            charts[spec["id"]] = dict(
                page=page, unit=str(spec.get("unit") or ""), categories=list(map(str, spec["categories"])),
                states=[], number_format=spec.get("number_format") or "",
                series=[dict(name=str(row["name"]), values=list(row["values"]),
                                       states=list(row.get("states") or [])) for row in data["series"]])
    return {"version": 1, "charts": charts, "review_texts": dict(review_texts or {})}


def _same_num(a, b) -> bool:
    if a is None or b is None:
        return a is b
    if type(a) in (int, float) and type(b) in (int, float):
        return format(float(a), ".15g") == format(float(b), ".15g")
    return a == b


def _points(chart, series):
    states = series.get("states") or []
    fallback = chart.get("states") or []
    for i, value in enumerate(series.get("values") or []):
        state = states[i] if i < len(states) else ""
        yield value, state or (fallback[i] if i < len(fallback) else "")


def _shown(value, state, fmt, unit):
    if state == "closed":
        return "闭馆"
    text = number(value, {"number_format": fmt})
    return text if value is None or text.endswith("%") else text + unit


def diff_chart_snapshots(prev_snapshot: dict | None, curr_snapshot: dict | None) -> list[dict]:
    """逐图表、逐系列、逐时点比较两次生成时的读数与状态变化。"""
    if not isinstance(prev_snapshot, dict) or not isinstance(curr_snapshot, dict):
        return []
    prev_charts = prev_snapshot.get("charts") if isinstance(prev_snapshot.get("charts"), dict) else {}
    curr_charts = curr_snapshot.get("charts") if isinstance(curr_snapshot.get("charts"), dict) else {}
    diffs: list[dict] = []
    for cid, curr in curr_charts.items():
        prev = prev_charts.get(cid)
        if not isinstance(prev, dict):
            continue
        cats = curr.get("categories") or []
        # 旧快照没有数字格式，原生图表回读有时没有单位。缺少一侧时沿用已知值。
        fmt = curr.get("number_format") or ""
        unit = curr.get("unit", prev.get("unit")) or ""
        before = (prev.get("number_format", fmt) or "", prev.get("unit", unit) or "")
        after = (fmt, unit)
        series = zip(prev.get("series") or [], curr.get("series") or [])
        for si, (was, now) in enumerate(series):
            pairs = zip(_points(prev, was), _points(curr, now))
            for i, ((old, old_state), (new, new_state)) in enumerate(pairs):
                same = _same_num(old, new) and old_state == new_state
                if same and before == after:
                    continue
                labels = {}
                if any(before) or any(after):
                    labels = dict(old_label=_shown(old, old_state, *before), new_label=_shown(new, new_state, *after))
                    if same and labels["old_label"] == labels["new_label"]:
                        continue
                diffs.append(dict(
                    chart=cid, page=curr.get("page", 0), unit=curr.get("unit", ""),
                    series_idx=si, series=now.get("name", ""), point_idx=i,
                    category=cats[i] if i < len(cats) else str(i), expr=f"{cid}:{si}:{i}",
                    old=old, new=new, old_state=old_state, new_state=new_state, **labels,
                ))
    return diffs


def number(value, spec):
    if value is None:
        return "缺测"
    value = Decimal(str(value))
    fmt = str(spec.get("number_format", ""))
    if re.fullmatch(r"0(?:\.0+)?%", fmt):
        places = len(fmt[2:-1]) if "." in fmt else 0
        return f"{value:.{places}%}"
    return format(value.normalize(), "f")


def _reading(spec, row, i):
    return "闭馆" if row.get("states") and row["states"][i] == "closed" else number(row["values"][i], spec)


def reading_grid(spec):
    unit = spec.get("unit")
    grid = [[f"系列（{unit}）" if unit else "系列", *spec["categories"]]]
    grid.extend([row["name"], *[_reading(spec, row, i) for i in range(len(row["values"]))]]
                for row in spec["series"])
    return grid


def resolve_value(expr, charts):
    m = re.fullmatch(r"([a-zA-Z0-9_-]+):(\d+):(\d+)(?:-(\d+))?", expr)
    if not m or m[1] not in charts:
        raise ValueError(f"图表读数引用无效：{expr}")
    spec = charts[m[1]]
    try:
        row = spec["series"][int(m[2])]
        if m[4] is None:
            return _reading(spec, row, int(m[3]))
        a, b = (row["values"][int(x)] for x in m.groups()[2:])
        if a is None or b is None:
            raise ValueError(f"缺测或闭馆不能计算差额：{expr}")
        return number(Decimal(str(a)) - Decimal(str(b)), spec)
    except IndexError as exc:
        raise ValueError(f"图表读数引用越界：{expr}") from exc


def _table(spec):
    box = spec.get("box")
    rows, cols = len(spec["series"]) + 1, len(spec["categories"]) + 1
    title = spec.get("title") or "各系列读数"
    if box is not None:
        w, h = box[2:]
        if min(w / cols, h / rows) < 28:
            raise ValueError(f"图表 {spec['id']} 空框太小，无法放下可读表格。请放大图框或提供网页图形。")
        size = max(28, min(40, int(h / rows * .55), int(w / cols * .28)))
    else:
        size = 28
    out = [f'<table data-yf-fallback="1" aria-label="{escape(str(title))}" '
           f'style="width:100%;height:100%;font-size:{size}px;line-height:1.15;'
           'color:inherit;table-layout:fixed;border-collapse:collapse;text-align:center">']
    for i, row in enumerate(reading_grid(spec)):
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
    if rows and rows[0] and text(rows[0][0]).startswith("系列") and (
            len(rows) != len(spec["series"]) + 1 or any(len(r) != len(spec["categories"]) + 1 for r in rows)):
        raise ValueError(f"{label} 网页表格行列数与清单不一致。")
    if rows and len(rows) == len(spec["series"]) + 1 and all(
            len(row) == len(spec["categories"]) + 1 for row in rows):
        if [text(v) for v in rows[0][1:]] != [str(c) for c in spec["categories"]]:
            raise ValueError(f"{label} 网页表格的分类或顺序不一致。")
        for row, series in zip(rows[1:], spec["series"]):
            if text(row[0]) != str(series["name"]):
                raise ValueError(f"{label} 网页系列名称不一致。")
            for i, (item, value) in enumerate(zip(row[1:], series["values"])):
                actual = text(item)
                expected = _reading(spec, series, i)
                if actual == expected or (expected == "缺测" and actual in ("—", "", "未记录")):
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
                if vals != [_reading(spec, row, i) for i in range(len(row["values"]))]:
                    raise ValueError(f"{label} 网页读数与清单不一致。")


_TRACKED_ATTRS = ("data-yf-native-chart", "data-yf-value", "data-yf-count-source", "data-yf-review-source")
_ACTIVE_CLASSES = frozenset({"on", "active", "filled", "occupied", "is-on", "selected", "checked"})
_UNIT_CLASSES = frozenset({"seat", "cell", "slot", "unit", "dot", "item", "off", "empty", "vacant"})
_CLOSED_TEXT_RE = re.compile(r"闭馆|停用|暂停|不开放|未开放|休馆|closed", re.I)
_MISSING_TEXT_RE = re.compile(r"缺测|未记录|暂无数据|缺失|无记录|missing|n/a", re.I)
_NON_METRIC_NUM_RE = re.compile(
    r"(?:(?<!\d)\d{4}\s*年\s*\d{1,2}\s*月(?:\s*\d{1,2}\s*[日号])?|"
    r"(?<!\d)\d{4}[-/]\d{1,2}[-/]\d{1,2}(?!\d)|(?<!\d)(?:[12]?\d|3[01])\s*[日号]|"
    r"(?<!\d)(?:(?:[01]?\d|2[0-3])[:：][0-5]\d(?:[:：][0-5]\d)?|24[:：]00(?:[:：]00)?)(?!\d)|"
    r"\d+\s*小时(?:自助|营业|开放|服务|值守|全天|热线)|"
    r"第\s*\d+\s*[页章节条款项])"
)


class _CountDiagramParser(HTMLParser):
    """统计显式声明 data-yf-count-source 的计数图内激活项与空位项，不改写原 HTML。"""
    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.active = 0
        self.inactive = 0
        self.text_parts: list[str] = []

    def _inspect(self, tag: str, attrs):
        a = dict(attrs)
        classes = {c.lower() for c in (a.get("class") or "").split()}
        is_active = bool(
            classes & _ACTIVE_CLASSES
            or str(a.get("data-active", "")).lower() in ("1", "true", "yes")
            or str(a.get("data-on", "")).lower() in ("1", "true", "yes")
            or str(a.get("data-filled", "")).lower() in ("1", "true", "yes")
            or str(a.get("aria-checked", "")).lower() == "true"
            or str(a.get("aria-pressed", "")).lower() == "true"
        )
        if is_active:
            self.active += 1
            return
        is_unit = bool(
            classes & _UNIT_CLASSES
            or "data-active" in a or "data-on" in a or "data-filled" in a
            or "data-seat" in a or "data-unit" in a or "data-cell" in a
            or a.get("aria-checked") == "false" or a.get("aria-pressed") == "false"
            or tag in ("i", "li", "rect", "circle")
        )
        if is_unit:
            self.inactive += 1

    def handle_starttag(self, tag, attrs):
        self._inspect(tag, attrs)

    def handle_startendtag(self, tag, attrs):
        self._inspect(tag, attrs)

    def handle_data(self, data):
        if data:
            self.text_parts.append(data)


def _check_count_diagram(page: int, expr: str, attrs: dict, body: str, charts: dict) -> dict:
    """核对声明来源的计数图，区分零值、缺测与闭馆。"""
    m = re.fullmatch(r"([A-Za-z0-9_-]+):(\d+):(\d+)", expr.strip())
    if not m or m[1] not in charts:
        raise ValueError(f"计数图数据来源无效：{expr}")
    try:
        row = charts[m[1]]["series"][int(m[2])]
        i = int(m[3])
        val = row["values"][i]
        expected_state = row["states"][i] if row.get("states") else ""
    except IndexError as exc:
        raise ValueError(f"计数图数据来源越界：{expr}") from exc
    parser = _CountDiagramParser()
    parser.feed(body)
    parser.close()
    text = " ".join("".join(parser.text_parts).split())
    declared_state = _norm_state(attrs.get("data-yf-state"))
    label = f"P{page} 计数图 {expr}"

    if val is None:
        state = "closed" if expected_state == "closed" else "missing"
        cue, name = (_CLOSED_TEXT_RE, "闭馆") if state == "closed" else (_MISSING_TEXT_RE, "缺测")
        if parser.active or (declared_state != state if declared_state else not cue.search(text)):
            raise ValueError(f"{label} 对应{name}，请标明 {state} 或{name}说明，且不得亮格。")
    else:
        if declared_state in ("missing", "closed") or (val and declared_state == "empty"):
            raise ValueError(f"{label} 的声明与清单状态冲突。")
        if val < 0 or val != int(val):
            raise ValueError(f"{label} 的清单值 {val} 不是非负整数，无法按计数格核对。")
        if parser.active != val:
            raise ValueError(f"{label} 显示 {parser.active} 项，与清单值 {val} 不一致。")
        state = "active" if val else "zero"
    return dict(page=page, source=expr, expected=val, state=state, shown=parser.active, ok=True)


def _match_review_diffs(source_spec: str, diffs: list[dict], charts: dict) -> list[dict]:
    """根据 data-yf-review-source 表达式筛出本次发生变更的读数差异。"""
    tokens = [tok.strip() for tok in re.split(r"[,;\s]+", source_spec or "") if tok.strip()]
    if not tokens:
        raise ValueError("data-yf-review-source 不能为空。")
    matched = {}
    for tok in tokens:
        m = re.fullmatch(r"([A-Za-z0-9_-]+)(?::(\d+)(?::(\d+)(?:-(\d+))?)?)?", tok)
        if not m or m[1] not in charts:
            raise ValueError(f"复查来源语法无效或引用了未知图表：{tok}")
        series = charts[m[1]]["series"]
        si = int(m[2]) if m[2] else None
        pts = {int(v) for v in m.groups()[2:] if v}
        if si is not None and (si >= len(series) or any(i >= len(series[si]["values"]) for i in pts)):
            raise ValueError(f"复查来源引用越界：{tok}")
        for d in diffs:
            if (d["chart"] == m[1] and d["series_idx"] < len(series)
                    and d["point_idx"] < len(series[d["series_idx"]]["values"])
                    and (si is None or d["series_idx"] == si)
                    and (not pts or d["point_idx"] in pts)):
                matched[d["expr"]] = d
    return list(matched.values())


_MEASURE = re.compile(
    r"(?<![A-Za-z0-9.])(?:([¥￥$])\s*)?([-+]?\d+(?:,\d{3})*(?:\.\d+)?)"
    r"(?:\s*(万元|亿元|美元|元|人次|人|席|座|小时|分钟|秒|天|周|个月|月|年|件|组|台|份|例|次|个|项|倍|%|％|℃|(?:ms|fps|px|pt|MB|GB|km|kg)(?![A-Za-z])))?",
    re.I,
)


def _readings(text):
    """按数字出现的顺序保留各自的计量单位。"""
    return [(num.replace(",", ""), unit.lower().replace("％", "%") or
             ("美元" if prefix == "$" else "元" if prefix else ""))
            for prefix, num, unit in _MEASURE.findall(text)]


def _mentions(values, change, charts):
    """只对照看得见的数字，已知单位不同的读数分开核对。"""
    if not values or change["old"] is None:
        return False
    label = change.get("old_label") or number(change["old"], charts[change["chart"]])
    readings = _readings(label)
    if not readings:
        return False
    display, unit = readings[0]
    if (new := change.get("new_label")) and (parts := _readings(new)):
        if unit == parts[0][1] and Decimal(display) == Decimal(parts[0][0]):
            return False
    if "old_label" not in change:
        unit = unit or str(change.get("unit") or "").lower().replace("％", "%")
    seen = values.get(Decimal(display))
    return bool(seen) and (not unit or "" in seen or unit in seen)


def change_summary(changes):
    return "；".join(f"{d['expr']}({d.get('old_label', d['old'])}→{d.get('new_label', d['new'])})"
                    for d in changes[:4])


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
        if sum(k in _TRACKED_ATTRS for k, _ in attrs) > 1:
            raise ValueError("一个元素不能同时声明多个图框或数据来源。")
        if any(k in a for k in _TRACKED_ATTRS):
            slot = (self.page, a, self.source_pos() + len(self.get_starttag_text()))
        self.stack.append((tag, previous, slot))

    def handle_startendtag(self, tag, attrs):
        if any(k in _TRACKED_ATTRS for k, _ in attrs):
            raise ValueError("图框、数据标注、计数图或复查来源需使用成对的起止标签。")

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


def prepare_charts_with_report(source, meta, *, previous_snapshot: dict | None = None):
    """返回 (临时源码, 正文引用绑定, 交付复核报告含快照差异/计数图/过时说明提示)。绝不改写原始分片与未声明正文。"""
    charts = {}
    pages = {}
    for page, slide in enumerate(meta["slides"], 1):
        for spec in slide.get("charts", []):
            key = spec["id"]
            if not isinstance(key, str) or not re.fullmatch("[A-Za-z0-9_-]+", key) or key in charts:
                raise ValueError(f"图表需要唯一 ID：{key}")
            box = spec.get("box")
            if box is not None:
                if not isinstance(box, (list, tuple)) or len(box) != 4 or not all(type(x) in (int, float) and math.isfinite(x) for x in box) or min(box[:2]) < 0 or min(box[2:]) <= 0:
                    raise ValueError(f"图表边界无效：{key}")
            charts[key], pages[key] = chart_data(spec), page

    curr_snap = chart_snapshot(meta, prepared=charts)
    value_diffs = diff_chart_snapshots(previous_snapshot, curr_snap)
    prev = previous_snapshot if isinstance(previous_snapshot, dict) else {}
    prev_review_texts = prev.get("review_texts") or {}
    pending = prev.get("pending_reviews") or {}
    if not isinstance(prev_review_texts, dict) or not isinstance(pending, dict):
        raise ValueError("图表复核快照格式错误。")

    # 重跑不能消掉未处理的提示。每个引用只保留最初的旧值，回退后自动解除。
    def review(key, spec, notes=None, *, old_key=None):
        carried = pending.get(old_key or key, {})
        if not isinstance(carried, dict) or not all(isinstance(d, dict) for d in carried.values()):
            raise ValueError(f"图表复核快照 {key} 格式错误。")
        matched = _match_review_diffs(spec, [*carried.values(), *value_diffs] if carried else value_diffs, charts)
        values = {}
        if notes and matched:
            for num, unit in _readings(_NON_METRIC_NUM_RE.sub(" ", notes)):
                values.setdefault(Decimal(num), set()).add(unit)
        result = {}
        for d in matched:
            expr = d["expr"]
            old = carried.get(expr)
            if old and (notes is None or _mentions(values, old, charts)):
                d = dict(d, old=old["old"], old_state=old["old_state"])
                if "old_label" in old or "new_label" in d:
                    fmt = charts[d["chart"]].get("number_format") or ""
                    d["old_label"] = old.get("old_label") or _shown(old["old"], old["old_state"], fmt, old.get("unit", ""))
                    d.setdefault("new_label", _shown(d["new"], d["new_state"], "", d.get("unit", "")))
            if (_same_num(d["old"], d["new"]) and d["old_state"] == d["new_state"]
                    and d.get("old_label") == d.get("new_label")):
                continue
            if notes is None or _mentions(values, d, charts):
                result[expr] = d
        if result:
            curr_snap.setdefault("pending_reviews", {})[key] = result
        return list(result.values())

    count_checks, review_refs, stale_reviews = [], [], []
    report = dict(snapshot=curr_snap, value_diffs=value_diffs, count_checks=count_checks,
                  review_refs=review_refs, stale_reviews=stale_reviews)
    lower_src = source.lower()
    if not charts and not any(attr in lower_src for attr in _TRACKED_ATTRS) and not any(
            slide.get("review_sources") not in (None, []) for slide in meta["slides"]):
        return source, [], report
    parser = _Slots(source)
    parser.feed(source)
    parser.close()
    if any(s[2] for s in parser.stack):
        raise ValueError("有图框或数据标注未闭合。")
    found, changes, bindings = set(), [], []
    curr_review_texts: dict[str, str] = {}
    # 无锚点的同文说明可能被插入的新段落挤到后一位，沿用旧快照中的来源与原句。
    by_copy = {(key.rsplit(":", 1)[0], text): key for key, text in prev_review_texts.items() if isinstance(text, str)}
    end = 0
    for page, attrs, left, right in sorted(parser.slots, key=lambda s: s[2]):
        if left < end:
            raise ValueError("图框与数据引用不能嵌套。")
        end = right
        page = page or (1 if not parser.count and len(meta["slides"]) == 1 else 0)
        body = source[left:right]
        if "data-yf-count-source" in attrs:
            expr = attrs["data-yf-count-source"] or ""
            if not page:
                raise ValueError(f"计数图来源需标注在页内独立容器上：{expr}")
            count_checks.append(_check_count_diagram(page, expr, attrs, body, charts))
            continue
        if "data-yf-review-source" in attrs:
            ref_spec = attrs["data-yf-review-source"] or ""
            if not page:
                raise ValueError(f"复查来源需标注在页内说明元素上：{ref_spec}")
            plain_text = " ".join(unescape(re.sub(r"<[^>]*>", "", body)).split())
            scope, anchor = f"P{page}:{ref_spec}", attrs.get("data-morph-id")
            ref_key = f"{scope}:{anchor or len(curr_review_texts)}"
            old_key = ref_key if anchor else by_copy.get((scope, plain_text), ref_key)
            curr_review_texts[ref_key] = plain_text
            review_refs.append(dict(page=page, source=ref_spec, text=plain_text, anchor=anchor))
            if prev_review_texts.get(old_key, plain_text) != plain_text:
                _match_review_diffs(ref_spec, [], charts)
            elif matched := review(ref_key, ref_spec, old_key=old_key):
                delta_txt = change_summary(matched)
                stale_reviews.append(dict(
                    page=page, kind="review_copy", source=ref_spec, text=plain_text, changes=matched,
                    message=f"P{page} 说明「{plain_text[:40]}」关联的数据已变更（{delta_txt}），原句未同步改写，请复核是否过时。"))
            continue
        if "data-yf-value" in attrs:
            expr = attrs["data-yf-value"] or ""
            if not page or "<" in body:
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
        if spec.get("web_layout") != "independent" and spec.get("box") is not None:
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

    for page, slide in enumerate(meta["slides"], 1):
        notes = str(slide.get("notes") or "").strip()
        sources = slide.get("review_sources")
        if sources is not None and sources != []:
            if not isinstance(sources, list) or not all(isinstance(src, str) and src.strip() for src in sources):
                raise ValueError(f"P{page} review_sources 需要非空的来源字符串列表。")
        elif notes and (value_diffs or pending):
            sources = {c["id"] for c in slide.get("charts") or []}
            sources.update(b[1].split(":")[0] for b in bindings if b[0] == page)
            sources.update(tok.split(":")[0] for r in review_refs + count_checks if r["page"] == page
                           for tok in re.split(r"[,;\s]+", r["source"]) if tok)
        if sources and (hits := review(f"notes:{page}", ",".join(sources), notes)):
            delta_txt = change_summary(hits)
            stale_reviews.append(dict(
                page=page, kind="speaker_notes", source=",".join(sorted(d["expr"] for d in hits)),
                text=notes[:60], changes=hits,
                message=f"P{page} 讲稿仍含变更前读数（{delta_txt}），请复核是否需要同步修订。"))

    curr_snap["review_texts"] = curr_review_texts
    chunks, start = [], 0
    for a, b, value in changes:
        chunks.extend((source[start:a], value))
        start = b
    chunks.append(source[start:])
    return "".join(chunks), bindings, report


def prepare_charts(source, meta):
    """兼容接口：返回临时源码与待核对的正文引用。绝不改写原始分片。"""
    html, bindings, _ = prepare_charts_with_report(source, meta)
    return html, bindings
