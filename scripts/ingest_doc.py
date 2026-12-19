#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""多源长文档直入大纲引擎（yf-ppt v4.2.0）。

支持 .md / .markdown / .txt / .docx（100% 纯标准库，兼容 python -S），
以及 .pdf（延迟导入 fitz / PyMuPDF）。
"""

from __future__ import annotations

import argparse
import json
import re
import sys
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Any

# DOCX 安全解压限制
MAX_SINGLE_FILE_BYTES = 8 * 1024 * 1024
MAX_TOTAL_UNCOMPRESSED_BYTES = 32 * 1024 * 1024

# WordprocessingML 命名空间
W_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

# 量化指标提取正则（排除 4 位年份）
METRIC_PATTERN = re.compile(
    r"(?<![A-Za-z0-9])([+\-]?(?:\d{1,3}(?:,\d{3})*|\d+)(?:\.\d+)?\s*(?:%|‰|x|X|倍|万|亿|千|亿元|万元|美元|元|个|项|天|小时|ms|s|TB|GB|MB))"
)
YEAR_ONLY_PATTERN = re.compile(r"^(?:19|20)\d{2}$")

# Markdown 标题与列表正则
MD_HEADING_RE = re.compile(r"^(#{1,3})\s+(.+?)\s*#*$")
MD_BULLET_RE = re.compile(r"^\s*(?:[-*+]|\d+[.)、])\s+(.+)$")
MD_TABLE_SEP_RE = re.compile(r"^\s*\|?(?:\s*:?-+:?\s*\|)+\s*:?-+:?\s*\|?\s*$")

# 默认中文 4 字导航标签池
DEFAULT_RAIL_TABS = ["背景洞察", "核心方案", "实施路径"]


def _normalize_text(text: str) -> str:
    """标准化空白字符并去除首尾空格。"""
    return re.sub(r"\s+", " ", text or "").strip()


def _extract_metrics(text: str) -> list[dict[str, str]]:
    """从文本中提取量化指标，自动排除孤立 4 位年份。"""
    metrics: list[dict[str, str]] = []
    seen: set[str] = set()
    for match in METRIC_PATTERN.finditer(text):
        raw_val = match.group(1).strip()
        if YEAR_ONLY_PATTERN.match(raw_val):
            continue
        if raw_val in seen:
            continue
        seen.add(raw_val)
        # 截取指标前后的简短上下文作为纯名词性标签（清洗尾部动词残片）
        start = max(0, match.start() - 14)
        prefix = text[start : match.start()].strip(" ，,。；;：:()（）[]【】-—")
        prefix = re.sub(r"(?:跃升至|提升至|增长至|控制在|稳定在|缩短至|缩短|达到|高达|超过|实现|约为|平均|累计|净增|降至|至|为|达|约)+$", "", prefix).strip(" ，,。；;：:")
        # 取最后一个短语子句，防止截断名词前半段
        tail_clause = re.split(r"[，,。；;：:\s]", prefix)[-1] if prefix else ""
        label = tail_clause[-10:] if tail_clause else "核心基准指标"
        metrics.append({"value": raw_val, "label": label})
        if len(metrics) >= 8:
            break
    return metrics


def _parse_md_table(lines: list[str]) -> dict[str, Any] | None:
    """将连续 Markdown 表格行解析为 headers + rows 结构。"""
    if len(lines) < 2:
        return None

    def _split_row(line: str) -> list[str]:
        cleaned = line.strip().strip("|")
        return [cell.strip() for cell in cleaned.split("|")]

    if not MD_TABLE_SEP_RE.match(lines[1]):
        return None
    headers = _split_row(lines[0])
    if not headers or all(not h for h in headers):
        return None
    rows: list[list[str]] = []
    for row_line in lines[2:]:
        if "|" not in row_line:
            break
        cells = _split_row(row_line)
        # 对齐列数
        if len(cells) < len(headers):
            cells.extend([""] * (len(headers) - len(cells)))
        elif len(cells) > len(headers):
            cells = cells[: len(headers)]
        rows.append(cells)
    return {"headers": headers, "rows": rows}


def _extract_markdown_or_txt(src: Path, ext: str) -> dict[str, Any]:
    """解析 Markdown 或纯文本文档。"""
    raw = src.read_text(encoding="utf-8", errors="replace")
    lines = raw.splitlines()

    title = src.stem
    subtitle = ""
    sections: list[dict[str, Any]] = []
    current: dict[str, Any] | None = None

    def _ensure_section(heading: str) -> dict[str, Any]:
        nonlocal current
        sec: dict[str, Any] = {
            "heading": heading.strip() or "核心内容",
            "bullets": [],
            "metrics": [],
            "tables": [],
        }
        sections.append(sec)
        current = sec
        return sec

    i = 0
    while i < len(lines):
        line = lines[i].rstrip()
        stripped = line.strip()
        if not stripped:
            i += 1
            continue

        # 识别 Markdown 标题
        m_head = MD_HEADING_RE.match(stripped)
        if m_head:
            level = len(m_head.group(1))
            text = _normalize_text(m_head.group(2))
            if level == 1 and title == src.stem:
                title = text
            elif level == 2 and not sections and not subtitle:
                subtitle = text
                _ensure_section(text)
            else:
                _ensure_section(text)
            i += 1
            continue

        # 识别 Markdown 表格
        if "|" in stripped and i + 1 < len(lines) and MD_TABLE_SEP_RE.match(lines[i + 1].strip()):
            table_lines = [stripped, lines[i + 1].strip()]
            j = i + 2
            while j < len(lines) and "|" in lines[j].strip():
                table_lines.append(lines[j].strip())
                j += 1
            parsed_tbl = _parse_md_table(table_lines)
            if parsed_tbl:
                target = current if current is not None else _ensure_section("数据对照")
                target["tables"].append(parsed_tbl)
                for row in parsed_tbl["rows"]:
                    row_text = " ".join(row)
                    target["metrics"].extend(_extract_metrics(row_text))
                i = j
                continue

        # 识别项目符号要点
        m_bul = MD_BULLET_RE.match(line)
        if m_bul:
            bullet_text = _normalize_text(m_bul.group(1))
            target = current if current is not None else _ensure_section("核心要点")
            target["bullets"].append(bullet_text)
            target["metrics"].extend(_extract_metrics(bullet_text))
            i += 1
            continue

        # 普通段落
        para = _normalize_text(stripped)
        if not sections and not subtitle and para != title and len(para) <= 80:
            subtitle = para
        else:
            target = current if current is not None else _ensure_section("背景概述")
            target["bullets"].append(para)
            target["metrics"].extend(_extract_metrics(para))
        i += 1

    if not sections:
        sections.append(
            {
                "heading": title,
                "bullets": [subtitle or "文档内容为空或待补充。"],
                "metrics": [],
                "tables": [],
            }
        )

    # 对每个章节的指标去重
    for sec in sections:
        dedup_metrics: list[dict[str, str]] = []
        seen_vals: set[str] = set()
        for item in sec["metrics"]:
            val = item.get("value", "")
            if val and val not in seen_vals:
                seen_vals.add(val)
                dedup_metrics.append(item)
        sec["metrics"] = dedup_metrics

    return {
        "source": str(src),
        "format": ext,
        "title": title,
        "subtitle": subtitle,
        "sections": sections,
    }


def _safe_read_docx_xml(src: Path) -> bytes:
    """安全读取 DOCX 中的 word/document.xml，防止 ZIP 炸弹与 XXE 注入。"""
    if not zipfile.is_zipfile(src):
        raise ValueError(f"不是有效的 DOCX 压缩包：{src}")

    with zipfile.ZipFile(src, "r") as zf:
        total_size = 0
        for info in zf.infolist():
            if info.file_size > MAX_SINGLE_FILE_BYTES:
                raise ValueError(
                    f"DOCX 单文件解压体积超过安全上限（8MB）：{info.filename} ({info.file_size} bytes)"
                )
            total_size += info.file_size
            if total_size > MAX_TOTAL_UNCOMPRESSED_BYTES:
                raise ValueError(
                    f"DOCX 全包解压体积超过安全上限（32MB）：{total_size} bytes"
                )

        if "word/document.xml" not in zf.namelist():
            raise ValueError(f"DOCX 缺少必需的 word/document.xml：{src}")

        data = zf.read("word/document.xml")
        if len(data) > MAX_SINGLE_FILE_BYTES:
            raise ValueError("word/document.xml 实际解压体积超过 8MB 安全上限")

        upper_head = data.upper()
        if b"<!DOCTYPE" in upper_head or b"<!ENTITY" in upper_head:
            raise ValueError("检测到不安全的 XML 实体声明（<!DOCTYPE / <!ENTITY），已拒绝解析")

        return data


def _get_docx_paragraph_style(p_elem: ET.Element) -> str:
    """提取 DOCX 段落样式名。"""
    p_pr = p_elem.find(f"{W_NS}pPr")
    if p_pr is None:
        return ""
    p_style = p_pr.find(f"{W_NS}pStyle")
    if p_style is None:
        return ""
    return p_style.attrib.get(f"{W_NS}val", "")


def _extract_elem_text(elem: ET.Element) -> str:
    """递归提取 WordprocessingML 元素内的全部 w:t 文本。"""
    texts = [t.text for t in elem.iter(f"{W_NS}t") if t.text]
    return _normalize_text("".join(texts))


def _extract_docx(src: Path) -> dict[str, Any]:
    """纯标准库解析 DOCX 文档。"""
    xml_bytes = _safe_read_docx_xml(src)
    root = ET.fromstring(xml_bytes)
    body = root.find(f"{W_NS}body")
    if body is None:
        raise ValueError(f"DOCX XML 缺少 w:body 节点：{src}")

    title = src.stem
    subtitle = ""
    sections: list[dict[str, Any]] = []
    current: dict[str, Any] | None = None

    def _ensure_section(heading: str) -> dict[str, Any]:
        nonlocal current
        sec: dict[str, Any] = {
            "heading": heading or "核心内容",
            "bullets": [],
            "metrics": [],
            "tables": [],
        }
        sections.append(sec)
        current = sec
        return sec

    heading_markers = ("heading1", "heading2", "heading3", "title", "标题", "副标题")

    for child in body:
        tag = child.tag
        if tag == f"{W_NS}p":
            text = _extract_elem_text(child)
            if not text:
                continue
            style = _get_docx_paragraph_style(child).lower()
            is_heading = any(marker in style for marker in heading_markers)
            if is_heading:
                if ("title" in style or style == "标题") and title == src.stem:
                    title = text
                elif "subtitle" in style or "副标题" in style:
                    subtitle = text
                else:
                    _ensure_section(text)
            else:
                target = current if current is not None else _ensure_section("正文概述")
                target["bullets"].append(text)
                target["metrics"].extend(_extract_metrics(text))

        elif tag == f"{W_NS}tbl":
            rows_data: list[list[str]] = []
            for tr in child.findall(f"{W_NS}tr"):
                cells: list[str] = []
                for tc in tr.findall(f"{W_NS}tc"):
                    cells.append(_extract_elem_text(tc))
                if any(cells):
                    rows_data.append(cells)
            if len(rows_data) >= 2:
                headers = rows_data[0]
                body_rows = rows_data[1:]
                target = current if current is not None else _ensure_section("表格数据")
                target["tables"].append({"headers": headers, "rows": body_rows})
                for row in body_rows:
                    target["metrics"].extend(_extract_metrics(" ".join(row)))

    if not sections:
        sections.append(
            {
                "heading": title,
                "bullets": [subtitle or "文档未包含可识别段落。"],
                "metrics": [],
                "tables": [],
            }
        )

    for sec in sections:
        seen_vals: set[str] = set()
        dedup: list[dict[str, str]] = []
        for m in sec["metrics"]:
            v = m.get("value", "")
            if v and v not in seen_vals:
                seen_vals.add(v)
                dedup.append(m)
        sec["metrics"] = dedup

    return {
        "source": str(src),
        "format": ".docx",
        "title": title,
        "subtitle": subtitle,
        "sections": sections,
    }


def _extract_pdf(src: Path) -> dict[str, Any]:
    """延迟导入 fitz (PyMuPDF) 解析 PDF 文档。"""
    try:
        import fitz  # type: ignore
    except ImportError as exc:
        raise RuntimeError(
            "读取 PDF 需要安装 pymupdf，可先转为 .md/.docx 或安装 pymupdf"
        ) from exc

    title = src.stem
    subtitle = ""
    sections: list[dict[str, Any]] = []

    with fitz.open(str(src)) as pdf_doc:
        for page_idx, page in enumerate(pdf_doc, start=1):
            text = page.get_text("text") or ""
            lines = [_normalize_text(line) for line in text.splitlines() if _normalize_text(line)]
            if not lines:
                continue
            heading = lines[0]
            body_lines = lines[1:]
            if page_idx == 1:
                title = heading
                if body_lines and len(body_lines[0]) <= 60:
                    subtitle = body_lines[0]
                    body_lines = body_lines[1:]
            metrics: list[dict[str, str]] = []
            seen_vals: set[str] = set()
            for b_line in body_lines:
                for m in _extract_metrics(b_line):
                    if m["value"] not in seen_vals:
                        seen_vals.add(m["value"])
                        metrics.append(m)
            sections.append(
                {
                    "heading": f"{heading}" if heading else f"第 {page_idx} 页",
                    "bullets": body_lines[:8],
                    "metrics": metrics,
                    "tables": [],
                }
            )

    if not sections:
        sections.append(
            {
                "heading": title,
                "bullets": ["PDF 未提取到可用文本。"],
                "metrics": [],
                "tables": [],
            }
        )

    return {
        "source": str(src),
        "format": ".pdf",
        "title": title,
        "subtitle": subtitle,
        "sections": sections,
    }


def extract_document_sections(src_path: Path | str) -> dict[str, Any]:
    """从 .md / .markdown / .txt / .docx / .pdf 提取结构化章节数据。"""
    src = Path(src_path)
    if not src.exists():
        raise FileNotFoundError(f"未找到输入文档：{src}")

    ext = src.suffix.lower()
    if ext in {".md", ".markdown", ".txt"}:
        return _extract_markdown_or_txt(src, ext)
    if ext == ".docx":
        return _extract_docx(src)
    if ext == ".pdf":
        return _extract_pdf(src)
    raise ValueError(f"不支持的文档格式：{ext}（仅支持 .md/.markdown/.txt/.docx/.pdf）")


def _close_unbalanced_brackets(text: str) -> str:
    """清理或闭合未配对的中英文括号，避免出现残缺标题。"""
    pairs = [("（", "）"), ("(", ")"), ("【", "】"), ("[", "]")]
    result = text.strip()
    for left, right in pairs:
        if result.count(left) > result.count(right):
            result += right * (result.count(left) - result.count(right))
        elif result.count(right) > result.count(left):
            excess = result.count(right) - result.count(left)
            for _ in range(excess):
                idx = result.rfind(right)
                if idx != -1:
                    result = result[:idx] + result[idx + 1 :]
    return result.strip()


def _trim_at_clause(text: str, max_chars: int) -> str:
    """在自然标点或空白边界精简长句，绝不半词硬切或遗留孤立括号。"""
    cleaned = _close_unbalanced_brackets(_normalize_text(text))
    if len(cleaned) <= max_chars:
        return cleaned
    window = cleaned[:max_chars]
    for sep in ("。", "；", "，", ";", ",", " "):
        pos = window.rfind(sep)
        if pos >= max(8, max_chars // 2):
            return _close_unbalanced_brackets(window[:pos].rstrip(" ，,。；;：:"))
    return _close_unbalanced_brackets(window.rstrip(" ，,。；;：:"))


def _split_item_title_body(raw_text: str) -> dict[str, str]:
    """按冒号、破折号或完整短子句拆分 title 与 body，严禁按固定字数半词硬切。"""
    cleaned = _normalize_text(raw_text)
    if not cleaned:
        return {"title": "核心要点", "body": "待补充具体说明。"}

    for sep in ("：", ":", "——", "—", " - "):
        if sep in cleaned:
            left, right = cleaned.split(sep, 1)
            left_c = _trim_at_clause(left.strip(" -*•"), 18)
            right_c = _trim_at_clause(right.strip(), 54)
            if left_c and right_c:
                return {"title": left_c, "body": right_c}

    # 若无显式分隔符，按完整短句拆分
    clauses = re.split(r"[，,。；;]", cleaned, maxsplit=1)
    if len(clauses) == 2:
        first = _trim_at_clause(clauses[0].strip(), 18)
        second = _trim_at_clause(clauses[1].strip(), 54)
        if first and second:
            return {"title": first, "body": second}

    return {"title": _trim_at_clause(cleaned, 18), "body": _trim_at_clause(cleaned, 54)}


def _extract_rail_tabs(sections: list[dict[str, Any]]) -> list[str]:
    """提炼 3 个完整的 4 字中文语义导航词，绝不半词截断。"""
    tabs: list[str] = []
    for sec in sections:
        heading = _normalize_text(sec.get("heading", ""))
        cjk_chunks = re.findall(r"[\u4e00-\u9fff]{4}", heading)
        if cjk_chunks:
            candidate = cjk_chunks[0]
            if candidate not in tabs:
                tabs.append(candidate)
        if len(tabs) == 3:
            break
    for fallback in DEFAULT_RAIL_TABS:
        if len(tabs) >= 3:
            break
        if fallback not in tabs:
            tabs.append(fallback)
    return tabs[:3]


def _build_diagram_from_section(sec: dict[str, Any], slide_idx: int) -> dict[str, Any]:
    """从章节表格或步骤构造符合 asym-compare 规范的 diagram 对象。"""
    items: list[dict[str, str]] = []
    tables = sec.get("tables", [])
    if tables:
        tbl = tables[0]
        headers = tbl.get("headers", [])
        for row in tbl.get("rows", [])[:4]:
            title = row[0] if row else "对比项"
            parts = []
            for h, val in zip(headers[1:], row[1:]):
                if h or val:
                    parts.append(f"{h}：{val}" if h else val)
            body = "；".join(parts) if parts else "详见原始文档表格。"
            items.append({"title": _close_unbalanced_brackets(title), "body": body})
    else:
        for bullet in sec.get("bullets", [])[:4]:
            items.append(_split_item_title_body(bullet))

    if len(items) < 2:
        items.append({"title": "基线对比", "body": "保留现有流程作为对照基准。"})
        if len(items) < 2:
            items.append({"title": "优化目标", "body": "围绕效率、质量与成本建立验收指标。"})

    return {
        "id": f"diag-s{slide_idx:02d}",
        "kind": "flow",
        "direction": "vertical" if len(items) >= 4 else "horizontal",
        "title": "",
        "items": items[:4],
    }


def build_plan_from_document(
    doc: dict[str, Any],
    *,
    max_slides: int = 12,
    atmosphere: str = "auto",
) -> dict[str, Any]:
    """将提取的文档结构转换为兼容 scene_recipes.scaffold_deck() 的 plan.json。"""
    if max_slides < 2:
        raise ValueError("max_slides 至少为 2")

    title = _normalize_text(str(doc.get("title", "文档演示文稿")))
    subtitle = _normalize_text(str(doc.get("subtitle", "结构化核心要点与行动方案")))
    sections: list[dict[str, Any]] = list(doc.get("sections", []))
    if not sections:
        sections = [{"heading": "核心内容", "bullets": [subtitle], "metrics": [], "tables": []}]

    rail_tabs = _extract_rail_tabs(sections)
    is_swiss = atmosphere == "swiss-grid"
    deck_palette = "swiss-grid" if is_swiss else "cinema-dusk"
    use_atm = "swiss-grid" if is_swiss else "editorial"

    # 预算：第 1 页封面 + 末页收尾 + 中间内容页
    max_middle = max(0, max_slides - 2)
    selected_sections = sections[:max_middle] if max_middle > 0 else []

    slides: list[dict[str, Any]] = []

    # 第 1 页：cover-dusk-push
    slides.append(
        {
            "slide_id": "doc-s01",
            "recipe": "cover-dusk-push",
            "palette": "swiss-grid" if is_swiss else "cinema-dusk",
            "atmosphere": use_atm,
            "eyebrow": "SWISS EXECUTIVE BRIEF" if is_swiss else "EXECUTIVE BRIEF",
            "title": _trim_at_clause(title, 26),
            "subtitle": _trim_at_clause(subtitle or "由原始文档自动提取并结构化编排", 46),
            "rail_tabs": rail_tabs,
            "rail_index": 0,
            "morph_anchors": ["scene-bg", "accent-rule"],
            "items": [],
            "notes": f"来源文档：{doc.get('source', '')}",
        }
    )

    prev_recipe = "cover-dusk-push"
    rotate_pool = (
        ["swiss-split-grid", "swiss-data-poster"]
        if is_swiss
        else ["xuan-rail-editorial", "editorial-push"]
    )
    rotate_cursor = 0

    for offset, sec in enumerate(selected_sections):
        slide_num = len(slides) + 1
        bullets = [_normalize_text(b) for b in sec.get("bullets", []) if _normalize_text(b)]
        metrics = list(sec.get("metrics", []))
        tables = list(sec.get("tables", []))
        heading = _trim_at_clause(_normalize_text(sec.get("heading", f"章节 {offset + 1}")), 22)
        has_steps = any(kw in heading for kw in ("步骤", "流程", "阶段", "路径", "对比", "方案", "架构"))

        # 第 2 页（总页 >= 3）：固定 editorial-push，共享 scene-bg / accent-rule Morph 锚点
        if offset == 0:
            recipe = "editorial-push"
            items = [_split_item_title_body(b) for b in bullets[:2]]
            if not items:
                items = [{"title": heading, "body": "提炼核心背景与关键目标。"}]
            slide_spec: dict[str, Any] = {
                "slide_id": f"doc-s{slide_num:02d}",
                "recipe": recipe,
                "palette": "swiss-grid" if is_swiss else "cinema-dusk",
                "atmosphere": use_atm,
                "eyebrow": f"OVERVIEW · 0{slide_num - 1}",
                "title": heading,
                "subtitle": "",
                "rail_tabs": rail_tabs,
                "rail_index": 0,
                "morph_anchors": ["scene-bg", "accent-rule"],
                "items": items,
                "notes": "；".join(bullets[:5]) if bullets else heading,
            }
        else:
            # 中间页按内容信号智能路由并杜绝相邻同配方重复
            if is_swiss:
                if len(metrics) >= 1 and prev_recipe != "swiss-data-poster":
                    recipe = "swiss-data-poster"
                elif (tables or has_steps) and prev_recipe != "swiss-split-grid":
                    recipe = "swiss-split-grid"
                else:
                    candidate = rotate_pool[rotate_cursor % len(rotate_pool)]
                    rotate_cursor += 1
                    if candidate == prev_recipe:
                        candidate = rotate_pool[rotate_cursor % len(rotate_pool)]
                        rotate_cursor += 1
                    recipe = candidate
                slide_pal = "swiss-grid"
            else:
                if (tables or has_steps) and prev_recipe != "asym-compare":
                    recipe = "asym-compare"
                    slide_pal = "xuan-paper"
                elif len(metrics) >= 2 and prev_recipe != "obsidian-arc-kpi":
                    recipe = "obsidian-arc-kpi"
                    slide_pal = "obsidian-silver"
                else:
                    candidate = rotate_pool[rotate_cursor % len(rotate_pool)]
                    rotate_cursor += 1
                    if candidate == prev_recipe:
                        candidate = rotate_pool[rotate_cursor % len(rotate_pool)]
                        rotate_cursor += 1
                    recipe = candidate
                    slide_pal = "xuan-paper" if recipe == "xuan-rail-editorial" else "apple-mist"

            item_cap = 3 if recipe in ("asym-compare", "swiss-data-poster", "swiss-split-grid") else 2
            items = [_split_item_title_body(b) for b in bullets[:item_cap]]
            if len(items) < 2 and tables:
                # 章节主体为表格时，从表格行提炼真实对比要点填充左栏，杜绝兜底废话与空洞
                tbl0 = tables[0]
                hdrs = tbl0.get("headers") or []
                for row in (tbl0.get("rows") or [])[:item_cap]:
                    if not row:
                        continue
                    r_title = _trim_at_clause(row[0], 16)
                    if len(row) >= 3 and row[1] and row[2]:
                        r_body = _trim_at_clause(f"从「{row[1]}」升级为「{row[2]}」", 48)
                    else:
                        pairs = [f"{h}：{v}" if h else v for h, v in zip(hdrs[1:], row[1:]) if v]
                        r_body = _trim_at_clause("；".join(pairs) or heading, 48)
                    if r_title and len(items) < item_cap:
                        items.append({"title": r_title, "body": r_body})
            if not items and metrics:
                items = [{"title": m["label"], "body": m["value"]} for m in metrics[:item_cap]]
            if not items:
                items = [{"title": heading, "body": "围绕核心维度推进结构化落地与验收。"}]

            rail_idx = min(2, max(0, int((offset / max(1, len(selected_sections))) * 3)))
            slide_spec = {
                "slide_id": f"doc-s{slide_num:02d}",
                "recipe": recipe,
                "palette": slide_pal,
                "atmosphere": use_atm,
                "eyebrow": f"SECTION · {slide_num - 1:02d}",
                "title": heading,
                "subtitle": "",
                "rail_tabs": rail_tabs,
                "rail_index": rail_idx,
                "items": items,
                "notes": "；".join(bullets[:6]) if bullets else heading,
            }
            if recipe == "asym-compare" or (recipe == "swiss-split-grid" and (tables or has_steps)):
                slide_spec["diagram"] = _build_diagram_from_section(sec, slide_num)
            if recipe in ("obsidian-arc-kpi", "swiss-data-poster", "swiss-split-grid") and metrics:
                slide_spec["metrics"] = metrics[:4]
            if recipe == "swiss-data-poster" and metrics:
                slide_spec["headline_value"] = metrics[0]["value"]
                slide_spec["headline_label"] = metrics[0]["label"]
                slide_spec["subtitle"] = (
                    f"同步覆盖 {len(metrics)} 项实测量化基准，以下三栏给出关键落地证据。"
                    if len(metrics) >= 2
                    else "以实测量化结果锚定核心收益，支撑规模化推广决策。"
                )

        slides.append(slide_spec)
        prev_recipe = recipe

    # 末页：finale-fade（1-3 条行动项）
    action_items: list[dict[str, str]] = []
    for sec in reversed(sections):
        for b in sec.get("bullets", []):
            if any(k in b for k in ("行动", "下一步", "建议", "推进", "完成", "落地", "确认")):
                action_items.append(_split_item_title_body(b))
                if len(action_items) >= 3:
                    break
        if len(action_items) >= 3:
            break
    if not action_items:
        action_items = [
            {"title": "确认关键目标", "body": "对齐核心指标、负责人与时间节点。"},
            {"title": "推进试点落地", "body": "先在重点场景验证并收集反馈数据。"},
            {"title": "定期复盘迭代", "body": "按周同步进展并持续优化方案。"},
        ]

    finale_num = len(slides) + 1
    slides.append(
        {
            "slide_id": f"doc-s{finale_num:02d}",
            "recipe": "finale-fade",
            "palette": "swiss-grid" if is_swiss else "obsidian-silver",
            "atmosphere": use_atm,
            "eyebrow": "NEXT STEPS",
            "title": "下一步行动",
            "subtitle": "聚焦可执行闭环，确保方案落地",
            "rail_tabs": rail_tabs,
            "rail_index": 2,
            "items": action_items[:3],
            "notes": "收尾行动项由文档内容汇总生成。",
        }
    )

    return {
        "schema": "yf-ppt-plan/v4",
        "title": title,
        "subtitle": subtitle,
        "atmosphere": use_atm,
        "palette": deck_palette,
        "rail_tabs": rail_tabs,
        "source": str(doc.get("source", "")),
        "slides": slides,
    }


def _load_scene_recipes_module() -> Any:
    """动态加载同目录下的 scene_recipes.py 模块。"""
    import importlib.util

    module_path = Path(__file__).resolve().parent / "scene_recipes.py"
    if not module_path.exists():
        raise FileNotFoundError(f"同目录缺少必需模块：{module_path}")
    spec = importlib.util.spec_from_file_location("scene_recipes", str(module_path))
    if spec is None or spec.loader is None:
        raise RuntimeError(f"无法加载模块规范：{module_path}")
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


def ingest_document_to_deck(
    src_path: Path | str,
    out_dir: Path | str,
    *,
    max_slides: int = 12,
    atmosphere: str = "auto",
    overwrite: bool = False,
) -> dict[str, Any]:
    """完整流水线：解析文档 -> 生成 plan -> 调用 scaffold_deck -> 写出 ingest-plan.json。"""
    src = Path(src_path)
    dst = Path(out_dir)
    doc = extract_document_sections(src)
    plan = build_plan_from_document(doc, max_slides=max_slides, atmosphere=atmosphere)

    scene_recipes = _load_scene_recipes_module()
    scene_recipes.scaffold_deck(dst, plan, overwrite=overwrite)

    dst.mkdir(parents=True, exist_ok=True)
    plan_path = dst / "ingest-plan.json"
    plan_path.write_text(json.dumps(plan, ensure_ascii=False, indent=2), encoding="utf-8")

    tables_extracted = sum(len(sec.get("tables", [])) for sec in doc.get("sections", []))
    recipes = [s.get("recipe", "") for s in plan.get("slides", [])]
    return {
        "ok": True,
        "source": str(src),
        "out_dir": str(dst),
        "slides": len(plan.get("slides", [])),
        "recipes": recipes,
        "tables_extracted": tables_extracted,
    }


def main(argv: list[str] | None = None) -> int:
    """命令行入口。"""
    parser = argparse.ArgumentParser(
        description="多源长文档直入大纲引擎（yf-ppt v4.2.0）"
    )
    parser.add_argument("source_doc", help="输入文档路径（.md/.markdown/.txt/.docx/.pdf）")
    parser.add_argument("--out", required=True, help="输出演示文稿目录")
    parser.add_argument("--max-slides", type=int, default=12, help="最大幻灯片页数（默认 12）")
    parser.add_argument(
        "--atmosphere",
        choices=["auto", "swiss-grid"],
        default="auto",
        help="视觉氛围模式（默认 auto）",
    )
    parser.add_argument("--overwrite", action="store_true", help="允许覆盖目标目录已有文件")
    parser.add_argument("--compact", action="store_true", help="以紧凑单行 JSON 输出结果")
    args = parser.parse_args(argv)

    try:
        result = ingest_document_to_deck(
            args.source_doc,
            args.out,
            max_slides=args.max_slides,
            atmosphere=args.atmosphere,
            overwrite=args.overwrite,
        )
    except Exception as exc:
        err_payload = {"ok": False, "error": str(exc)}
        print(json.dumps(err_payload, ensure_ascii=False), file=sys.stderr)
        return 1

    indent = None if args.compact else 2
    print(json.dumps(result, ensure_ascii=False, indent=indent))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
