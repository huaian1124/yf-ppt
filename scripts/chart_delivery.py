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


def chart_snapshot(meta, *, review_texts: dict[str, str] | None = None) -> dict:
    """提取清单中所有图表的可读数快照（保留 0、null 缺测与显式状态），供下次改数时比对差异。"""
    charts = {}
    for page, slide in enumerate(meta.get("slides") or [], 1):
        for spec in slide.get("charts") or []:
            key = spec["id"]
            charts[key] = {
                "page": page,
                "unit": str(spec.get("unit") or ""),
                "categories": [str(c) for c in spec.get("categories") or []],
                "states": [_norm_state(s) for s in (spec.get("states") or [])],
                "series": [
                    {
                        "name": str(s.get("name") or ""),
                        "values": list(s.get("values") or []),
                        "states": [_norm_state(st) for st in (s.get("states") or [])],
                    }
                    for s in (spec.get("series") or [])
                ],
            }
    return {"version": 1, "charts": charts, "review_texts": dict(review_texts or {})}


def _same_num(a, b) -> bool:
    if a is None or b is None:
        return a is b
    if type(a) in (int, float) and type(b) in (int, float):
        return format(float(a), ".15g") == format(float(b), ".15g")
    return a == b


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
        c_states_all = curr.get("states") or []
        p_states_all = prev.get("states") or []
        curr_series = curr.get("series") or []
        prev_series = prev.get("series") or []
        for s_idx, cs in enumerate(curr_series):
            if s_idx >= len(prev_series):
                continue
            ps = prev_series[s_idx]
            c_vals = cs.get("values") or []
            p_vals = ps.get("values") or []
            c_st = cs.get("states") or []
            p_st = ps.get("states") or []
            for p_idx in range(min(len(c_vals), len(p_vals))):
                old_v, new_v = p_vals[p_idx], c_vals[p_idx]
                old_state = (p_st[p_idx] if p_idx < len(p_st) and p_st[p_idx]
                             else (p_states_all[p_idx] if p_idx < len(p_states_all) else ""))
                new_state = (c_st[p_idx] if p_idx < len(c_st) and c_st[p_idx]
                             else (c_states_all[p_idx] if p_idx < len(c_states_all) else ""))
                if not _same_num(old_v, new_v) or old_state != new_state:
                    diffs.append({
                        "chart": cid,
                        "page": curr.get("page", 0),
                        "series_idx": s_idx,
                        "series": cs.get("name", ""),
                        "point_idx": p_idx,
                        "category": cats[p_idx] if p_idx < len(cats) else str(p_idx),
                        "expr": f"{cid}:{s_idx}:{p_idx}",
                        "unit": curr.get("unit", ""),
                        "old": old_v,
                        "new": new_v,
                        "old_state": old_state,
                        "new_state": new_state,
                    })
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


_TRACKED_ATTRS = ("data-yf-native-chart", "data-yf-value", "data-yf-count-source", "data-yf-review-source")
_ACTIVE_CLASSES = frozenset({"on", "active", "filled", "occupied", "is-on", "selected", "checked"})
_UNIT_CLASSES = frozenset({"seat", "cell", "slot", "unit", "dot", "item", "off", "empty", "vacant"})
_CLOSED_TEXT_RE = re.compile(r"闭馆|停用|暂停|不开放|未开放|休馆|closed", re.I)
_MISSING_TEXT_RE = re.compile(r"缺测|未记录|暂无数据|缺失|无记录|missing|n/a", re.I)
_NON_METRIC_NUM_RE = re.compile(
    r"(?:\b\d{4}\s*年\s*\d{1,2}\s*月(?:\s*\d{1,2}\s*[日号])?|"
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


def _resolve_point(expr: str, charts: dict):
    """解析 chart:series:index，返回 (spec, series_idx, point_idx, value, state)。"""
    m = re.fullmatch(r"([A-Za-z0-9_-]+):(\d+):(\d+)", expr.strip())
    if not m or m[1] not in charts:
        raise ValueError(f"计数图数据来源无效：{expr}")
    spec = charts[m[1]]
    s_idx, p_idx = int(m[2]), int(m[3])
    try:
        row = spec["series"][s_idx]
        val = row["values"][p_idx]
    except IndexError as exc:
        raise ValueError(f"计数图数据来源越界：{expr}") from exc
    r_states = row.get("states") or []
    c_states = spec.get("states") or []
    state = _norm_state(r_states[p_idx] if p_idx < len(r_states) and r_states[p_idx]
                        else (c_states[p_idx] if p_idx < len(c_states) else ""))
    return spec, s_idx, p_idx, val, state


def _check_count_diagram(page: int, expr: str, attrs: dict, body: str, charts: dict) -> dict:
    """核对声明来源的计数图激活数量，严格区分 0、null 缺测与闭馆/停用三态。"""
    spec, s_idx, p_idx, val, expected_state = _resolve_point(expr, charts)
    parser = _CountDiagramParser()
    parser.feed(body)
    parser.close()
    text = " ".join("".join(parser.text_parts).split())
    declared_state = _norm_state(attrs.get("data-yf-state"))
    label = f"P{page} 计数图 {expr}"

    if expected_state == "closed":
        if parser.active != 0 or (declared_state != "closed" and not _CLOSED_TEXT_RE.search(text)):
            raise ValueError(f"{label} 对应闭馆/停用状态，需标明 data-yf-state=\"closed\" 或闭馆说明且不得亮格，勿画成普通空厅。")
        return {"page": page, "source": expr, "expected": val, "state": "closed", "shown": parser.active, "ok": True}

    if val is None or expected_state == "missing":
        has_missing_cue = declared_state == "missing" or bool(_MISSING_TEXT_RE.search(text))
        if parser.active != 0 or not has_missing_cue or declared_state == "empty":
            raise ValueError(f"{label} 对应缺测（null），需标明 data-yf-state=\"missing\" 或缺测说明，不得画成 0 格空厅。")
        return {"page": page, "source": expr, "expected": None, "state": "missing", "shown": parser.active, "ok": True}

    if declared_state in ("missing", "closed"):
        raise ValueError(f"{label} 清单有实测值 {val}，但图区标记为 {declared_state} 状态冲突。")
    if not isinstance(val, (int, float)) or isinstance(val, bool) or val < 0 or float(val) != int(val):
        raise ValueError(f"{label} 的清单值 {val} 不是非负整数，无法按计数格核对。")
    expected_count = int(val)
    if parser.active != expected_count:
        raise ValueError(f"{label} 显示 {parser.active} 项，与清单值 {expected_count} 不一致。")
    return {"page": page, "source": expr, "expected": expected_count, "state": "zero" if expected_count == 0 else "active",
            "shown": parser.active, "ok": True}


def _match_review_diffs(source_spec: str, diffs: list[dict], charts: dict) -> list[dict]:
    """根据 data-yf-review-source 表达式筛出本次发生变更的读数差异。"""
    tokens = [tok.strip() for tok in re.split(r"[,;\s]+", source_spec or "") if tok.strip()]
    if not tokens:
        raise ValueError("data-yf-review-source 不能为空。")
    matched: list[dict] = []
    seen: set[tuple[str, int, int]] = set()
    for tok in tokens:
        m_diff = re.fullmatch(r"([A-Za-z0-9_-]+):(\d+):(\d+)-(\d+)", tok)
        m_pt = re.fullmatch(r"([A-Za-z0-9_-]+):(\d+):(\d+)", tok)
        m_ser = re.fullmatch(r"([A-Za-z0-9_-]+):(\d+)", tok)
        m_chart = re.fullmatch(r"([A-Za-z0-9_-]+)", tok)
        if m_diff:
            cid, si, p1, p2 = m_diff[1], int(m_diff[2]), int(m_diff[3]), int(m_diff[4])
            if cid not in charts:
                raise ValueError(f"复查来源引用了未知图表：{tok}")
            pts = {p1, p2}
            cands = [d for d in diffs if d["chart"] == cid and d["series_idx"] == si and d["point_idx"] in pts]
        elif m_pt:
            cid, si, pi = m_pt[1], int(m_pt[2]), int(m_pt[3])
            if cid not in charts:
                raise ValueError(f"复查来源引用了未知图表：{tok}")
            cands = [d for d in diffs if d["chart"] == cid and d["series_idx"] == si and d["point_idx"] == pi]
        elif m_ser:
            cid, si = m_ser[1], int(m_ser[2])
            if cid not in charts:
                raise ValueError(f"复查来源引用了未知图表：{tok}")
            cands = [d for d in diffs if d["chart"] == cid and d["series_idx"] == si]
        elif m_chart:
            cid = m_chart[1]
            if cid not in charts:
                raise ValueError(f"复查来源引用了未知图表：{tok}")
            cands = [d for d in diffs if d["chart"] == cid]
        else:
            raise ValueError(f"复查来源语法无效：{tok}")
        for d in cands:
            key = (d["chart"], d["series_idx"], d["point_idx"])
            if key not in seen:
                seen.add(key)
                matched.append(d)
    return matched


def _notes_mention_old_value(notes: str, old_val) -> bool:
    """检查讲稿是否仍出现旧数值，先剥除日期、页码与「24 小时自助」等非读数固定表达防止误报。"""
    if old_val is None or not notes:
        return False
    cleaned = _NON_METRIC_NUM_RE.sub(" ", notes)
    tok = number(old_val, {})
    return bool(re.search(rf"(?<![0-9.]){re.escape(tok)}(?![0-9.])", cleaned))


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
            box = spec["box"]
            if len(box) != 4 or not all(type(x) in (int, float) and math.isfinite(x) for x in box) or min(box[:2]) < 0 or min(box[2:]) <= 0:
                raise ValueError(f"图表边界无效：{key}")
            series_grid(spec)
            charts[key], pages[key] = spec, page

    curr_snap = chart_snapshot(meta)
    value_diffs = diff_chart_snapshots(previous_snapshot, curr_snap)
    prev_review_texts = (previous_snapshot or {}).get("review_texts") if isinstance(previous_snapshot, dict) else {}
    if not isinstance(prev_review_texts, dict):
        prev_review_texts = {}

    lower_src = source.lower()
    if not charts and not any(attr in lower_src for attr in _TRACKED_ATTRS):
        return source, [], {
            "snapshot": curr_snap,
            "value_diffs": value_diffs,
            "count_checks": [],
            "review_refs": [],
            "stale_reviews": [],
        }
    parser = _Slots(source)
    parser.feed(source)
    parser.close()
    if any(s[2] for s in parser.stack):
        raise ValueError("有图框或数据标注未闭合。")
    found, changes, bindings = set(), [], []
    count_checks: list[dict] = []
    review_refs: list[dict] = []
    stale_reviews: list[dict] = []
    curr_review_texts: dict[str, str] = {}
    end = 0
    for page, attrs, left, right in sorted(parser.slots, key=lambda s: s[2]):
        if left < end:
            raise ValueError("图框与数据引用不能嵌套。")
        end = right
        page = page or (1 if not parser.count and len(meta["slides"]) == 1 else 0)
        body = source[left:right]
        if "data-yf-count-source" in attrs:
            expr = attrs["data-yf-count-source"] or ""
            if not page or "data-yf-native-chart" in attrs or "data-yf-value" in attrs:
                raise ValueError(f"计数图来源需标注在页内独立容器上：{expr}")
            count_checks.append(_check_count_diagram(page, expr, attrs, body, charts))
            continue
        if "data-yf-review-source" in attrs:
            ref_spec = attrs["data-yf-review-source"] or ""
            if not page or "data-yf-native-chart" in attrs:
                raise ValueError(f"复查来源需标注在页内说明元素上：{ref_spec}")
            plain_text = " ".join(unescape(re.sub(r"<[^>]*>", "", body)).split())
            matched = _match_review_diffs(ref_spec, value_diffs, charts)
            ref_key = f"P{page}:{ref_spec}:{attrs.get('data-morph-id') or len(curr_review_texts)}"
            curr_review_texts[ref_key] = plain_text
            review_refs.append({
                "page": page,
                "source": ref_spec,
                "text": plain_text,
                "anchor": attrs.get("data-morph-id"),
            })
            if matched:
                old_text = prev_review_texts.get(ref_key)
                if old_text is None or old_text == plain_text:
                    delta_txt = "；".join(f"{d['expr']}({d['old']}→{d['new']})" for d in matched[:4])
                    stale_reviews.append({
                        "page": page,
                        "kind": "review_copy",
                        "source": ref_spec,
                        "text": plain_text,
                        "changes": matched,
                        "message": f"P{page} 说明「{plain_text[:40]}」关联的数据已变更（{delta_txt}），原句未同步改写，请复核是否过时。",
                    })
            continue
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

    # 讲稿复查：仅在有关联图表数值变更且讲稿出现旧值或显式声明 review_sources 时提醒，不改写讲稿原文
    if value_diffs:
        for page_no, slide in enumerate(meta.get("slides") or [], 1):
            notes = str(slide.get("notes") or "").strip()
            if not notes:
                continue
            slide_chart_ids = {c["id"] for c in (slide.get("charts") or []) if isinstance(c, dict) and c.get("id")}
            explicit_sources = slide.get("review_sources") or []
            cand_diffs: list[dict] = []
            if explicit_sources:
                for src_expr in explicit_sources:
                    cand_diffs.extend(_match_review_diffs(str(src_expr), value_diffs, charts))
            else:
                # 若本页有图表或页面上有指向变更图表的引用，则检查讲稿是否残留旧读数
                page_ref_charts = {
                    r["source"].split(":", 1)[0] for r in review_refs if r["page"] == page_no
                } | {
                    b[1].split(":", 1)[0] for b in bindings if b[0] == page_no
                } | {
                    c["source"].split(":", 1)[0] for c in count_checks if c["page"] == page_no
                }
                related = slide_chart_ids | page_ref_charts
                cand_diffs = [d for d in value_diffs if d["chart"] in related]
            hit_diffs = [d for d in cand_diffs if _notes_mention_old_value(notes, d["old"])]
            if hit_diffs:
                delta_txt = "；".join(f"{d['expr']}({d['old']}→{d['new']})" for d in hit_diffs[:4])
                stale_reviews.append({
                    "page": page_no,
                    "kind": "speaker_notes",
                    "source": ",".join(sorted({d["expr"] for d in hit_diffs})),
                    "text": notes[:60],
                    "changes": hit_diffs,
                    "message": f"P{page_no} 讲稿仍含变更前读数（{delta_txt}），请复核是否需要同步修订。",
                })

    curr_snap["review_texts"] = curr_review_texts
    chunks, start = [], 0
    for a, b, value in changes:
        chunks.extend((source[start:a], value))
        start = b
    chunks.append(source[start:])
    return "".join(chunks), bindings, {
        "snapshot": curr_snap,
        "value_diffs": value_diffs,
        "count_checks": count_checks,
        "review_refs": review_refs,
        "stale_reviews": stale_reviews,
    }


def prepare_charts(source, meta):
    """兼容接口：返回临时源码与待核对的正文引用。绝不改写原始分片。"""
    html, bindings, _ = prepare_charts_with_report(source, meta)
    return html, bindings
