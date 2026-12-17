#!/usr/bin/env python3
"""将旧版 PPTX 只读抽取并重构为中式高审美纯 Morph 工程。

本模块绝不修改源文件，提取标题、正文要点、指标、原生图表、原生表格与演讲备注，
自动映射到 scene_recipes.py 的 8 套高审美配方与 4 大中式氛围色板，生成可直接
交付 build.py first-draft 编译的完整工程目录。
"""
from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path
from typing import Any

# 合法的 XML 1.0 非法控制字符正则（保留 \t \n \r）
_XML_ILLEGAL_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")
# 纯页码、分页符与装饰性分隔符号正则
_PAGE_NUM_RE = re.compile(r"^\s*(?:第\s*)?\d+(?:\s*/\s*\d+|\s*页)?\s*$")
_DECOR_ONLY_RE = re.compile(r"^[\s\-–—_=·•|/\\.:;，。、]+$")
# 含数字指标提取正则（如 98.4%、3.6x、4200万、0.42ms、+35%、1.2亿）
_METRIC_RE = re.compile(
    r"(?P<value>[+\-±]?\d+(?:,\d{3})*(?:\.\d+)?\s*(?:%|‰|倍|[xX]|万亿|亿元|万元|亿|万|千|ms|s|min|hr|GB|TB|MB|KB|FPS|px|bp|pt|℃)?)"
)
# 阶段/步骤关键词提示
_STAGE_HINT_RE = re.compile(r"^(?:阶段|步骤|第[一二三四五六七八九十\d]+[步阶段项]|0?[1-4][.、:：]|Phase\s*\d|Step\s*\d)", re.IGNORECASE)

_VALID_ATMOSPHERES = ("auto", "cinema-dusk", "xuan-paper", "apple-mist", "obsidian-silver")
_MID_ALTERNATING_RECIPES = (
    ("editorial-push", "cinema-dusk"),
    ("xuan-rail-editorial", "xuan-paper"),
    ("mist-gallery-focus", "apple-mist"),
)


def _clean_text(raw: Any) -> str:
    """剔除非法 XML 1.0 控制字符并规整空白。"""
    if raw is None:
        return ""
    s = _XML_ILLEGAL_RE.sub("", str(raw))
    s = s.replace("\r\n", "\n").replace("\r", "\n")
    lines = [re.sub(r"[ \t\u00a0]+", " ", ln).strip() for ln in s.split("\n")]
    return "\n".join(ln for ln in lines if ln).strip()


def _clean_one_line(raw: Any) -> str:
    """清洗为单行文本，剔除控制字符并压缩多余空格。"""
    return re.sub(r"\s+", " ", _clean_text(raw)).strip()


def _safe_num(val: Any) -> float | None:
    """尝试将值转换为有限浮点数，拒绝布尔值与 NaN/Inf。"""
    if isinstance(val, bool) or val is None:
        return None
    try:
        num = float(val)
    except (TypeError, ValueError):
        return None
    if num != num or num in (float("inf"), float("-inf")):
        return None
    return num


def _format_metric_number(num: float) -> str:
    """将数字格式化为紧凑易读的指标主值。"""
    if abs(num) >= 1000:
        return f"{num:,.0f}"
    if float(num).is_integer():
        return f"{int(num)}"
    return f"{num:.2f}".rstrip("0").rstrip(".")


def _is_hidden_slide(slide: Any) -> bool:
    """判断幻灯片是否为隐藏页。"""
    el = getattr(slide, "_element", None)
    if el is None:
        return False
    show = el.get("show")
    return show in ("0", "false", "False")


def _shape_pos(shape: Any) -> tuple[int, int]:
    """读取形状左上角坐标 (top, left)，缺失时回退为大数以排在末尾。"""
    top = getattr(shape, "top", None)
    left = getattr(shape, "left", None)
    return (
        int(top) if top is not None else 10**9,
        int(left) if left is not None else 10**9,
    )


def _max_font_pt(shape: Any) -> float:
    """读取文本框内最大字号（pt），缺失时返回 0。"""
    if not getattr(shape, "has_text_frame", False):
        return 0.0
    best = 0.0
    for p in shape.text_frame.paragraphs:
        for r in p.runs:
            sz = getattr(r.font, "size", None)
            if sz is not None:
                try:
                    best = max(best, float(sz.pt))
                except Exception:
                    pass
        psz = getattr(p.font, "size", None)
        if psz is not None:
            try:
                best = max(best, float(psz.pt))
            except Exception:
                pass
    return best


def _extract_metric_from_text(text: str) -> dict[str, str] | None:
    """从短句中识别量化指标，拆分为 {'value': ..., 'label': ...}。"""
    s = _clean_one_line(text)
    if not s or len(s) > 48:
        return None
    m = _METRIC_RE.search(s)
    if not m:
        return None
    val = m.group("value").strip()
    # 排除单纯年份或极短序号（如 "1." / "2025"）
    digits_only = re.sub(r"\D", "", val)
    if not digits_only:
        return None
    has_unit = any(ch in val for ch in "%‰+xX倍亿万千msGBTBMBKB℃") or ("." in val)
    if len(val) <= 2 and not has_unit:
        return None
    if re.fullmatch(r"(19|20)\d{2}", val):
        return None
    label = (s[: m.start()] + " " + s[m.end() :]).strip(" :：-–—|·，。；,")
    label = re.sub(r"\s+", " ", label).strip()
    if not label:
        label = "核心指标"
    if len(label) > 44:
        cut = label[:44].rstrip()
        # 绝不在未闭合括号内截断
        for open_p, close_p in (("（", "）"), ("(", ")")):
            if cut.count(open_p) > cut.count(close_p):
                cut = cut[: cut.rfind(open_p)].rstrip(" ，、；：:-")
        label = cut or label[:44]
    return {"value": val, "label": label}


def _infer_chart_type(chart: Any) -> str:
    """将 python-pptx 图表枚举映射为 yf-deck.json 标准类型。"""
    raw_name = str(getattr(chart, "chart_type", "")).upper()
    if "LINE" in raw_name:
        return "line"
    if "BAR" in raw_name and "COLUMN" not in raw_name:
        return "bar"
    return "column"


def _extract_chart(shape: Any, slide_no: int, chart_idx: int, warnings: list[str]) -> dict[str, Any] | None:
    """提取原生 PPTX 图表数值并转为 yf-deck.json 标准 chart dict。"""
    try:
        chart = shape.chart
    except Exception as exc:
        warnings.append(f"第 {slide_no} 页第 {chart_idx} 个图表读取失败：{exc}")
        return None

    title = ""
    try:
        if chart.has_title and chart.chart_title.text_frame:
            title = _clean_one_line(chart.chart_title.text_frame.text)
    except Exception:
        title = ""

    categories: list[str] = []
    try:
        plots = list(chart.plots)
        if plots:
            for cat in plots[0].categories:
                categories.append(_clean_one_line(getattr(cat, "label", cat)))
    except Exception:
        categories = []

    series_out: list[dict[str, Any]] = []
    try:
        for s_idx, ser in enumerate(chart.series, start=1):
            vals_raw = list(ser.values)
            vals_clean: list[float] = []
            valid_count = 0
            for v in vals_raw:
                nv = _safe_num(v)
                if nv is None:
                    vals_clean.append(0.0)
                else:
                    vals_clean.append(round(nv, 4))
                    valid_count += 1
            if valid_count == 0:
                continue
            s_name = _clean_one_line(getattr(ser, "name", "")) or f"系列{s_idx}"
            series_out.append({"name": s_name, "values": vals_clean})
    except Exception as exc:
        warnings.append(f"第 {slide_no} 页第 {chart_idx} 个图表系列解析失败：{exc}")
        return None

    if not series_out:
        warnings.append(f"第 {slide_no} 页第 {chart_idx} 个图表无有效数值，已忽略。")
        return None

    max_len = max(len(s["values"]) for s in series_out)
    if not categories:
        categories = [f"类目{i}" for i in range(1, max_len + 1)]
    elif len(categories) < max_len:
        categories.extend(f"类目{i}" for i in range(len(categories) + 1, max_len + 1))
    elif len(categories) > max_len:
        categories = categories[:max_len]

    for s in series_out:
        if len(s["values"]) < max_len:
            s["values"].extend([0.0] * (max_len - len(s["values"]))) 
        elif len(s["values"]) > max_len:
            s["values"] = s["values"][:max_len]

    inferred_title = title
    if not inferred_title and series_out:
        first_s = str(series_out[0].get("name") or "").strip()
        if first_s and not first_s.startswith("系列"):
            inferred_title = first_s
    return {
        "id": f"chart-p{slide_no:02d}-{chart_idx}",
        "type": _infer_chart_type(chart),
        "title": inferred_title or f"核心数据趋势",
        "categories": categories,
        "series": series_out,
    }


def _extract_table(shape: Any) -> dict[str, Any] | None:
    """提取原生 PPTX 表格为 headers 与 rows。"""
    tbl = shape.table
    if not tbl.rows:
        return None
    all_rows: list[list[str]] = []
    for row in tbl.rows:
        cells = [_clean_one_line(c.text) for c in row.cells]
        if any(cells):
            all_rows.append(cells)
    if not all_rows:
        return None
    headers = all_rows[0]
    body = all_rows[1:] if len(all_rows) > 1 else []
    return {"headers": headers, "rows": body}


def extract_source_deck(pptx_path: Path | str) -> dict[str, Any]:
    """只读解析源 PPTX 文件，跳过隐藏页并抽取各页核心语义要素。"""
    from pptx import Presentation  # 延迟导入以便环境探测
    from pptx.enum.shapes import PP_PLACEHOLDER

    src = Path(pptx_path)
    if not src.exists():
        raise FileNotFoundError(f"找不到源 PPTX 文件：{src}")

    prs = Presentation(str(src))
    warnings: list[str] = []
    skipped_hidden: list[int] = []
    raw_slides: list[dict[str, Any]] = []
    line_page_freq: dict[str, set[int]] = {}

    title_ph_types = {PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE}
    subtitle_ph_types = {PP_PLACEHOLDER.SUBTITLE}

    for orig_idx, slide in enumerate(prs.slides, start=1):
        if _is_hidden_slide(slide):
            skipped_hidden.append(orig_idx)
            continue

        page_no = len(raw_slides) + 1
        title = ""
        subtitle = ""
        text_blocks: list[tuple[int, int, float, str, bool]] = []
        charts: list[dict[str, Any]] = []
        tables: list[dict[str, Any]] = []
        chart_idx = 0

        shapes = sorted(slide.shapes, key=_shape_pos)
        for sh in shapes:
            top, left = _shape_pos(sh)
            if getattr(sh, "has_chart", False):
                chart_idx += 1
                c = _extract_chart(sh, page_no, chart_idx, warnings)
                if c is not None:
                    charts.append(c)
                continue

            if getattr(sh, "has_table", False):
                t = _extract_table(sh)
                if t is not None:
                    tables.append(t)
                continue

            if not getattr(sh, "has_text_frame", False):
                continue

            ph_type = None
            try:
                if getattr(sh, "is_placeholder", False):
                    ph_type = sh.placeholder_format.type
            except Exception:
                ph_type = None

            full_txt = _clean_text(sh.text_frame.text)
            if not full_txt:
                continue

            if ph_type in title_ph_types and not title:
                title = _clean_one_line(full_txt)
                continue
            if ph_type in subtitle_ph_types and not subtitle:
                subtitle = _clean_one_line(full_txt)
                continue

            fsize = _max_font_pt(sh)
            is_top_area = top < int(getattr(prs, "slide_height", 6858000) * 0.25)
            text_blocks.append((top, left, fsize, full_txt, is_top_area))

        # 若无占位符标题，按靠上且字号最大启发式识别标题
        if not title and text_blocks:
            candidates = sorted(
                enumerate(text_blocks),
                key=lambda item: (not item[1][4], -item[1][2], item[1][0], item[1][1]),
            )
            best_i = candidates[0][0]
            cand_txt = _clean_one_line(text_blocks[best_i][3])
            if cand_txt and not _PAGE_NUM_RE.match(cand_txt):
                title = cand_txt
                text_blocks.pop(best_i)

        # 封面次级大字识别为 subtitle
        if page_no == 1 and not subtitle and text_blocks:
            sub_candidates = sorted(
                enumerate(text_blocks),
                key=lambda item: (-item[1][2], item[1][0], item[1][1]),
            )
            sub_i = sub_candidates[0][0]
            sub_txt = _clean_one_line(text_blocks[sub_i][3])
            if sub_txt and sub_txt != title:
                subtitle = sub_txt
                text_blocks.pop(sub_i)

        bullets: list[str] = []
        for _top, _left, _fsize, blk, _is_top in sorted(text_blocks, key=lambda x: (x[0], x[1])):
            for ln in blk.split("\n"):
                s = _clean_one_line(ln)
                if not s or _PAGE_NUM_RE.match(s) or _DECOR_ONLY_RE.match(s):
                    continue
                if s == title or s == subtitle:
                    continue
                bullets.append(s)
                line_page_freq.setdefault(s, set()).add(page_no)

        # 演讲备注
        notes = ""
        try:
            if getattr(slide, "has_notes_slide", False):
                notes = _clean_text(slide.notes_slide.notes_text_frame.text)
        except Exception:
            notes = ""

        raw_slides.append(
            {
                "page": page_no,
                "source_page": orig_idx,
                "title": title or f"第 {page_no} 页",
                "subtitle": subtitle,
                "bullets": bullets,
                "charts": charts,
                "tables": tables,
                "notes": notes,
            }
        )

    # 过滤重复页眉页脚（在 >= 3 页且覆盖率 >= 50% 的相同短文本视为页眉页脚）
    total_visible = len(raw_slides)
    repeated_headers = {
        txt
        for txt, pages in line_page_freq.items()
        if total_visible >= 3 and len(txt) <= 32 and len(pages) >= max(3, int(total_visible * 0.5 + 0.99))
    }

    slides_out: list[dict[str, Any]] = []
    for sd in raw_slides:
        cleaned_bullets = [b for b in sd["bullets"] if b not in repeated_headers]
        metrics: list[dict[str, str]] = []
        seen_metric_vals: set[str] = set()
        for b in cleaned_bullets:
            m = _extract_metric_from_text(b)
            if m and m["value"] not in seen_metric_vals:
                seen_metric_vals.add(m["value"])
                metrics.append(m)
        sd["bullets"] = cleaned_bullets
        sd["metrics"] = metrics
        slides_out.append(sd)

    deck_title = slides_out[0]["title"] if slides_out else src.stem
    return {
        "source": str(src),
        "title": deck_title,
        "visible_slides": total_visible,
        "skipped_hidden_pages": skipped_hidden,
        "slides": slides_out,
        "warnings": warnings,
    }


def _summarize_rail_tab(title: str, fallback: str) -> str:
    """将冗长页标题智能提炼为 4–6 字完整语义导览标签，绝不半词硬切。"""
    cleaned = _clean_one_line(title)
    if not cleaned:
        return fallback
    # 剔除前导年份与序号
    cleaned = re.sub(r"^(?:20\d{2}\s*年?|第[一二三四五六七八九十\d]+[章部分节]\s*|[0-9]{1,2}[.、:：\s]+)", "", cleaned).strip()
    # 优先匹配高频汇报语义词，输出工整 4 字标签
    keyword_map = (
        (("复盘", "总览", "概览", "背景", "总结"), "年度复盘"),
        (("突破", "创新", "技术", "方案", "架构"), "技术突破"),
        (("效率", "趋势", "营收", "增长", "数据", "走势"), "数据实证"),
        (("指标", "表现", "绩效", "考核", "核心", "成果"), "核心指标"),
        (("计划", "行动", "落地", "路线", "里程碑", "规划"), "行动计划"),
        (("结论", "决策", "建议", "致谢"), "决策共识"),
    )
    for kws, tag in keyword_map:
        if any(k in cleaned for k in kws):
            return tag
    # 按标点拆分取首个完整短语
    clause = re.split(r"[：:·—\-，,（(]", cleaned)[0].strip()
    if 2 <= len(clause) <= 6:
        return clause
    return fallback


def _pick_rail_tabs(slides: list[dict[str, Any]], user_tabs: list[str] | None) -> list[str]:
    """生成 3 个完整无截断且与正文章节一一对应的导览标签（封面与封底不显示导轨）。"""
    if user_tabs:
        cleaned = [_clean_one_line(t) for t in user_tabs if _clean_one_line(t)]
        if len(cleaned) >= 3:
            return cleaned[:3]
    n = len(slides)
    if n <= 3:
        return ["总览复盘", "核心实证", "行动落地"]
    # 仅封面(0)与封底(n-1)无顶导轨，优先取正文中段 3 个代表页，保证 P3/P4 等页导轨高亮与当页主题精确对应
    if n >= 5:
        idxs = [1, n // 2, n - 2]
        fallback = ["技术突破", "数据实证", "核心指标"]
    else:
        idxs = [0, 1, n - 2]
        fallback = ["总览复盘", "数据实证", "核心指标"]
    tabs: list[str] = []
    for pos, idx in enumerate(idxs):
        tag = _summarize_rail_tab(slides[idx].get("title", ""), fallback[pos])
        if tag in tabs:
            tag = fallback[pos]
        tabs.append(tag)
    return tabs


def _build_diagram_from_slide(sd: dict[str, Any], page_no: int) -> dict[str, Any]:
    """将阶段要点或表格构造为原生 flow/layers 图解结构，避免纯文字卡片堆砌。"""
    bullets = sd.get("bullets", [])
    tables = sd.get("tables", [])
    diag_id = f"diagram-s{page_no:02d}"
    if tables:
        tbl = tables[0]
        headers = tbl.get("headers", [])
        rows = tbl.get("rows", [])
        nodes: list[dict[str, str]] = []
        for r_idx, row in enumerate(rows[:4], start=1):
            label = _clean_one_line(row[0]) if row else f"层级 {r_idx}"
            detail = " · ".join(_clean_one_line(c) for c in row[1:3] if _clean_one_line(c))
            if not detail and len(headers) > 1:
                detail = _clean_one_line(headers[1])
            nodes.append({"title": label[:16], "body": detail[:36] or "核心要素"})
        if len(nodes) < 2:
            nodes = [{"title": _clean_one_line(h)[:14], "body": "表格维度"} for h in headers[:4]]
        while len(nodes) < 2:
            nodes.append({"title": f"维度 {len(nodes) + 1}", "body": "核心指标"})
        return {"id": diag_id, "kind": "layers", "title": sd.get("title", "结构对比"), "items": nodes[:4]}

    items: list[dict[str, str]] = []
    for idx, b in enumerate(bullets[:4], start=1):
        parts = re.split(r"[:：—]\s*|\s+-\s+", b, maxsplit=1)
        if len(parts) == 2 and parts[0].strip() and parts[1].strip():
            items.append({"title": parts[0].strip()[:14], "body": parts[1].strip()[:36]})
        else:
            items.append({"title": f"阶段 {idx}", "body": b[:36]})
    while len(items) < 2:
        items.append({"title": f"阶段 {len(items) + 1}", "body": _clean_one_line(sd.get("title", "核心推进"))[:36]})
    return {"id": diag_id, "kind": "flow", "title": sd.get("title", "推进路径"), "items": items[:4]}


def _bullets_to_items(
    bullets: list[str],
    *,
    limit: int = 3,
    fallback_title: str = "核心要点",
) -> list[dict[str, str]]:
    """将源 PPT 提炼的要点列表转换为 scene_recipes 所需的 items 结构体（零半词硬切片、零假词）。"""
    out: list[dict[str, str]] = []
    for idx, raw in enumerate(bullets[:limit], start=1):
        txt = _clean_one_line(raw)
        if not txt:
            continue
        # 剔除源稿自带前缀编号（如 "1. " / "01、"），避免与配方序号重叠
        stripped = re.sub(r"^(?:0?[1-9][.、\s]+|第[一二三四五六七八九十]+[条项步][:：\s]*)", "", txt).strip() or txt
        parts = re.split(r"[:：—]\s*|\s+-\s+", stripped, maxsplit=1)
        if len(parts) == 2 and 2 <= len(parts[0].strip()) <= 22 and parts[1].strip():
            heading = parts[0].strip()
            body = parts[1].strip()
        else:
            # 1) 若含完整时间节点（如 "1月前" / "2月底前" / "3月中旬" / "Q1"），以时间里程碑作完整小标题，全文入正文
            m_time = re.match(
                r"^((?:20\d{2}\s*年?)?(?:Q[1-4]|[一二三四]季度|\d{1,2}月(?:上旬|中旬|下旬|底前|底|前|初|内)?))\s*(.+)$",
                stripped,
            )
            if m_time and m_time.group(2).strip():
                lead = m_time.group(1).strip()
                heading = f"{lead}落地节点"
                body = stripped
            else:
                # 2) 按逗号/分号/句号拆分：优先挑选完整且精炼的子句（如结论子句）作小标题，绝不按字数半词硬切
                clauses = [c.strip("。；;，, ") for c in re.split(r"[，,；;。]", stripped) if c.strip("。；;，, ")]
                if len(clauses) >= 2:
                    short_clauses = [c for c in clauses if 4 <= len(c) <= 18]
                    if short_clauses:
                        # 结论常位于末句或较短子句，优先选末条合格短句作标题，全文其余部分作正文
                        heading = short_clauses[-1]
                        rest = "，".join(c for c in clauses if c != heading)
                        body = (rest + "。") if rest else stripped
                    else:
                        heading = fallback_title[:16]
                        body = stripped
                elif len(stripped) <= 20:
                    heading = stripped.rstrip("。；;")
                    body = f"围绕「{heading}」明确执行路径与量化复盘节点。"
                else:
                    heading = fallback_title[:16]
                    body = stripped
        out.append({"index": f"{idx:02d}", "heading": heading[:24], "body": body[:84], "meta": ""})
    if not out:
        out.append({"index": "01", "heading": fallback_title[:24], "body": "保留原稿核心论点并重塑版面秩序。", "meta": ""})
    return out


def _chart_headline_value(chart: dict[str, Any]) -> tuple[str, str]:
    """从图表主系列中提取最大或末值作为左侧视觉锚点大字。"""
    series_list = chart.get("series") or []
    if not series_list:
        return ("--", "核心指标")
    main_ser = series_list[0]
    vals = [v for v in (main_ser.get("values") or []) if _safe_num(v) is not None]
    cats = chart.get("categories") or []
    if not vals:
        return ("--", main_ser.get("name", "核心指标"))
    last_val = vals[-1]
    max_val = max(vals)
    use_val = max_val if max_val > last_val * 1.1 else last_val
    idx = vals.index(use_val)
    cat_label = cats[idx] if idx < len(cats) else ""
    desc = f"{main_ser.get('name', '指标')} · {cat_label}".strip(" ·")
    return (_format_metric_number(float(use_val)), desc or "峰值表现")


def build_redesign_plan(
    extracted: dict[str, Any],
    *,
    atmosphere: str = "auto",
    rail_tabs: list[str] | None = None,
) -> dict[str, Any]:
    """根据抽取内容自动匹配 8 套高审美配方与 4 大中式氛围色板。"""
    if atmosphere not in _VALID_ATMOSPHERES:
        raise ValueError(f"不支持的氛围色板：{atmosphere}，可选 {_VALID_ATMOSPHERES}")

    slides = extracted.get("slides") or []
    total = len(slides)
    tabs = _pick_rail_tabs(slides, rail_tabs)
    planned_slides: list[dict[str, Any]] = []
    alt_cursor = 0
    prev_recipe = ""
    prev_rail_idx: int | None = None
    _RAIL_RECIPES = {"xuan-rail-editorial", "mist-gallery-focus", "obsidian-arc-kpi", "asym-compare", "data-focus"}

    for idx, sd in enumerate(slides):
        page_no = idx + 1
        title = _clean_one_line(sd.get("title", f"第 {page_no} 页"))
        subtitle = _clean_one_line(sd.get("subtitle", ""))
        bullets = [_clean_one_line(b) for b in (sd.get("bullets") or []) if _clean_one_line(b)]
        metrics = list(sd.get("metrics") or [])
        charts = list(sd.get("charts") or [])
        tables = list(sd.get("tables") or [])
        orig_notes = _clean_text(sd.get("notes", ""))

        # 默认节奏分配（保证 cover-dusk-push 后第 2 页共享 Morph 锚点，且相邻页不重复同一配方）
        if idx == 0:
            recipe = "cover-dusk-push"
            slide_atmo = "cinema-dusk" if atmosphere == "auto" else atmosphere
        elif total >= 2 and idx == total - 1:
            recipe = "finale-fade"
            slide_atmo = "obsidian-silver" if atmosphere == "auto" else atmosphere
        elif charts:
            recipe = "data-focus"
            slide_atmo = "apple-mist" if atmosphere == "auto" else atmosphere
        elif idx == 1:
            # cover-dusk-push 仅含 scene-bg/accent-rule，第 2 页优先用 editorial-push 承接 1.12x 景深微推
            if tables or (len(bullets) >= 3 and any(_STAGE_HINT_RE.match(b) for b in bullets[:4])):
                recipe = "asym-compare"
                slide_atmo = "xuan-paper" if atmosphere == "auto" else atmosphere
            else:
                recipe = "editorial-push"
                slide_atmo = "cinema-dusk" if atmosphere == "auto" else atmosphere
        elif len(metrics) >= 2 and prev_recipe != "obsidian-arc-kpi":
            recipe = "obsidian-arc-kpi"
            slide_atmo = "obsidian-silver" if atmosphere == "auto" else atmosphere
        elif (tables or (len(bullets) >= 3 and any(_STAGE_HINT_RE.match(b) for b in bullets[:4]))) and prev_recipe != "asym-compare":
            recipe = "asym-compare"
            slide_atmo = "xuan-paper" if atmosphere == "auto" else atmosphere
        else:
            recipe, auto_atmo = _MID_ALTERNATING_RECIPES[alt_cursor % len(_MID_ALTERNATING_RECIPES)]
            alt_cursor += 1
            if recipe == prev_recipe:
                recipe, auto_atmo = _MID_ALTERNATING_RECIPES[alt_cursor % len(_MID_ALTERNATING_RECIPES)]
                alt_cursor += 1
            slide_atmo = auto_atmo if atmosphere == "auto" else atmosphere

        if total >= 5:
            # 3 个导轨标签对应正文中段 (idx=1..total-2)，线性映射到 0/1/2
            mid_span = max(1, total - 3)
            rail_idx = min(2, max(0, round((idx - 1) * 2 / mid_span)))
        else:
            rail_idx = min(2, idx * 3 // max(1, total))
        if recipe in _RAIL_RECIPES and prev_rail_idx is not None and rail_idx == prev_rail_idx:
            rail_idx = (prev_rail_idx + 1) % 3

        # 按配方角色生成贴合业务语境的眉标，避免落入通用英文设计模板词
        _EYEBROW_BY_RECIPE = {
            "cover-dusk-push": "EXECUTIVE BRIEF · MORPH EDITION",
            "editorial-push": f"SECTION {page_no - 1:02d} · KEY INSIGHTS",
            "xuan-rail-editorial": f"SECTION {page_no - 1:02d} · STRUCTURAL VIEW",
            "mist-gallery-focus": f"SECTION {page_no - 1:02d} · VISUAL FOCUS",
            "obsidian-arc-kpi": f"SECTION {page_no - 1:02d} · CORE METRICS",
            "asym-compare": f"SECTION {page_no - 1:02d} · ARCHITECTURE",
            "data-focus": f"SECTION {page_no - 1:02d} · DATA EVIDENCE",
            "finale-fade": "FINALE · ACTION PLAN",
        }
        # 组织配方载荷（同时兼容 scene_recipes 的 palette/items/rail_index 字段与计划审计字段）
        payload: dict[str, Any] = {
            "page": page_no,
            "recipe": recipe,
            "palette": slide_atmo,
            "atmosphere": slide_atmo,
            "eyebrow": _EYEBROW_BY_RECIPE.get(recipe, f"SECTION {page_no:02d}"),
            "title": title,
            "subtitle": subtitle,
            "bullets": bullets[:6],
            "rail_tabs": tabs,
            "rail_index": rail_idx,
            "active_tab": tabs[rail_idx],
        }

        if recipe == "finale-fade":
            actions = [b for b in bullets[:3] if len(b) >= 4]
            if not actions:
                actions = [f"明确下一阶段围绕「{title}」的落地负责人与里程碑节点"]
            payload["actions"] = actions
            payload["bullets"] = actions
            payload["items"] = _bullets_to_items(actions, limit=3, fallback_title=title)

        elif recipe == "data-focus":
            primary_chart = dict(charts[0])
            if not primary_chart.get("title") or primary_chart.get("title") == "核心数据趋势":
                primary_chart["title"] = title
            h_val, h_lbl = _chart_headline_value(primary_chart)
            payload["chart"] = primary_chart
            payload["headline_value"] = h_val
            payload["headline_label"] = h_lbl
            payload["items"] = _bullets_to_items(bullets, limit=2, fallback_title=title)

        elif recipe == "obsidian-arc-kpi":
            payload["metrics"] = metrics[:3]

        elif recipe == "asym-compare":
            payload["diagram"] = _build_diagram_from_slide(sd, page_no)
            payload["items"] = _bullets_to_items(bullets, limit=3, fallback_title=title)
            if tables:
                payload["tables"] = tables[:1]

        elif recipe == "editorial-push":
            ep_bullets = list(bullets)
            if not ep_bullets and metrics:
                ep_bullets = [f"{m['value']}：{m['label']}" for m in metrics[:3]]
            payload["items"] = _bullets_to_items(ep_bullets, limit=3, fallback_title=title)

        elif recipe == "xuan-rail-editorial":
            payload["items"] = _bullets_to_items(bullets, limit=3, fallback_title=title)

        elif recipe == "mist-gallery-focus":
            payload["caption"] = " · ".join(bullets[:2]) if bullets else (subtitle or title)

        prev_recipe = recipe
        prev_rail_idx = rail_idx if recipe in _RAIL_RECIPES else None

        # 演讲备注：保留原稿，缺失时自动补全简明提纲
        if orig_notes:
            payload["notes"] = orig_notes
            payload["notes_source"] = "original"
        else:
            note_lines = [f"本页主题：{title}"]
            if bullets:
                note_lines.append("要点提示：" + "；".join(bullets[:3]))
            elif charts:
                note_lines.append(f"数据说明：重点解读图表「{charts[0].get('title', '')}」的关键变化。")
            payload["notes"] = "\n".join(note_lines)
            payload["notes_source"] = "generated"

        planned_slides.append(payload)

    return {
        "schema": "yf-redesign-plan/v1",
        "source": extracted.get("source", ""),
        "title": _clean_one_line(extracted.get("title", "演示文稿")),
        "atmosphere": atmosphere,
        "rail_tabs": tabs,
        "visible_slides": total,
        "skipped_hidden_pages": list(extracted.get("skipped_hidden_pages") or []),
        "slides": planned_slides,
        "warnings": list(extracted.get("warnings") or []),
    }


def _load_scene_recipes() -> Any:
    """动态加载同目录的 scene_recipes 模块。"""
    script_dir = str(Path(__file__).resolve().parent)
    if script_dir not in sys.path:
        sys.path.insert(0, script_dir)
    import scene_recipes  # type: ignore

    return scene_recipes


def redesign_pptx(
    pptx_path: Path | str,
    out_dir: Path | str,
    *,
    atmosphere: str = "auto",
    overwrite: bool = False,
) -> dict[str, Any]:
    """执行端到端 PPTX 只读重构并落盘完整工程目录与 redesign-plan.json。"""
    src = Path(pptx_path).resolve()
    dst = Path(out_dir).resolve()

    # 严禁覆盖源文件或直接污染源文件同级目录造成冲突
    if dst == src:
        raise ValueError("输出目录不能与源 PPTX 文件相同。")
    if dst == src.parent and not overwrite:
        raise ValueError("为保护源文件，请指定独立的输出子目录，而非源 PPTX 所在目录。")

    extracted = extract_source_deck(src)
    plan = build_redesign_plan(extracted, atmosphere=atmosphere)

    scene_recipes = _load_scene_recipes()
    dst.mkdir(parents=True, exist_ok=True)
    scene_recipes.scaffold_deck(dst, plan, overwrite=overwrite)

    plan_path = dst / "redesign-plan.json"
    plan_path.write_text(json.dumps(plan, ensure_ascii=False, indent=2), encoding="utf-8")

    recipes_used = [s["recipe"] for s in plan["slides"]]
    charts_preserved = sum(1 for s in plan["slides"] if "chart" in s)
    tables_extracted = sum(len(s.get("tables", [])) for s in extracted.get("slides", []))
    notes_preserved = sum(1 for s in plan["slides"] if s.get("notes_source") == "original")

    return {
        "ok": True,
        "source": str(src),
        "out_dir": str(dst),
        "slides": len(plan["slides"]),
        "recipes": recipes_used,
        "charts_preserved": charts_preserved,
        "tables_extracted": tables_extracted,
        "notes_preserved": notes_preserved,
        "warnings": plan.get("warnings", []),
    }


def main(argv: list[str] | None = None) -> int:
    """命令行入口。"""
    parser = argparse.ArgumentParser(
        description="将老旧 PPTX 只读抽取并一键重构为中式高审美纯 Morph 工程目录。"
    )
    parser.add_argument("source_pptx", help="源 .pptx 文件路径（只读访问）")
    parser.add_argument("--out", required=True, dest="out_dir", help="输出工程目录")
    parser.add_argument(
        "--atmosphere",
        default="auto",
        choices=list(_VALID_ATMOSPHERES),
        help="主氛围色板（默认 auto 自动形成深浅节奏）",
    )
    parser.add_argument("--overwrite", action="store_true", help="允许覆盖输出目录内已有文件")
    parser.add_argument("--compact", action="store_true", help="输出紧凑单行 JSON 摘要")
    args = parser.parse_args(argv)

    summary = redesign_pptx(
        args.source_pptx,
        args.out_dir,
        atmosphere=args.atmosphere,
        overwrite=args.overwrite,
    )
    if args.compact:
        print(json.dumps(summary, ensure_ascii=False, separators=(",", ":")))
    else:
        print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
