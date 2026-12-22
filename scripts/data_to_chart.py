#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""yf-ppt v4.3.0 CSV/XLSX 纯 Python 标准库真实数据直出图表引擎（兼容 python -S）。"""

from __future__ import annotations

import argparse
import csv
import io
import json
import math
import re
import sys
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Any

MAX_SINGLE_FILE_BYTES = 8 * 1024 * 1024
MAX_TOTAL_UNCOMPRESSED_BYTES = 32 * 1024 * 1024

_XML_ILLEGAL_CTRL_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")
_CELL_REF_RE = re.compile(r"^([A-Za-z]+)(\d+)$")
_TIME_TOKEN_RE = re.compile(
    r"(^q[1-4]$|^20\d{2}|^19\d{2}|\d{1,2}月|jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec|周|季度|年度|yr)",
    re.IGNORECASE,
)
_PCT_HEADER_RE = re.compile(r"(%|占比|增速|同比|环比|增长率|率|rate|ratio|growth|share|yoy|mom|pct)", re.IGNORECASE)
_FUNNEL_STAGE_RE = re.compile(
    r"(曝光|展示|访问|浏览|点击|注册|线索|意向|激活|试用|付费|成交|转化|留存|复购|stage|step|visit|signup|trial|paid|convert)",
    re.IGNORECASE,
)
_START_HEADER_RE = re.compile(r"(start|begin|开始|起始|启动)", re.IGNORECASE)
_END_HEADER_RE = re.compile(r"(end|finish|due|结束|截止|完成)", re.IGNORECASE)
_GROUP_HEADER_RE = re.compile(r"(group|phase|category|team|owner|阶段|分组|类别|负责)", re.IGNORECASE)
_PROGRESS_HEADER_RE = re.compile(r"(progress|pct|done|进度|完成率)", re.IGNORECASE)
_SOURCE_HEADER_RE = re.compile(r"(source|from|origin|src|来源|起点|上游|流出)", re.IGNORECASE)
_TARGET_HEADER_RE = re.compile(r"(target|to|dest|dst|目标|去向|下游|流入)", re.IGNORECASE)
_RADAR_DIM_HEADER_RE = re.compile(r"(维度|能力|评估|基准|dimension|axis|capability|benchmark)", re.IGNORECASE)

SUPPORTED_CHART_KINDS = {
    "column",
    "bar",
    "line",
    "combo",
    "heatmap",
    "gantt",
    "funnel",
    "waterfall",
    "slope",
    "dumbbell",
    "sankey",
    "radar",
}


def _safe_xml_fromstring(raw: bytes, label: str) -> ET.Element:
    """安全解析 XML：拦截 XXE 并清洗 XML 1.0 非法控制字符。"""
    upper = raw.upper()
    if b"<!DOCTYPE" in upper or b"<!ENTITY" in upper:
        raise ValueError(f"检测到不安全的 XML 声明（防 XXE）: {label}")
    text = raw.decode("utf-8", errors="replace")
    text = _XML_ILLEGAL_CTRL_RE.sub("", text)
    return ET.fromstring(text)


def _local_name(tag: str) -> str:
    """剥离 XML 命名空间前缀。"""
    if "}" in tag:
        return tag.split("}", 1)[1]
    return tag


def _col_letters_to_index(letters: str) -> int:
    """将 Excel 列字母（如 A, C, AA）转换为 0-based 列索引。"""
    idx = 0
    for ch in letters.upper():
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx - 1


def _parse_number(raw: str) -> tuple[float | None, bool]:
    """清洗数字字符串，返回 (数值或 None, 是否带百分号)。"""
    s = raw.strip()
    if not s:
        return None, False
    has_pct = s.endswith("%")
    if has_pct:
        s = s[:-1].strip()
    # 去除货币符号与千分位逗号
    s = s.replace(",", "").replace("¥", "").replace("￥", "").replace("$", "").strip()
    if not s:
        return None, False
    try:
        val = float(s)
    except ValueError:
        return None, False
    if math.isnan(val) or math.isinf(val):
        return None, False
    return val, has_pct


def _read_zip_member(zf: zipfile.ZipFile, name: str) -> bytes:
    """带单文件大小限制读取 ZIP 成员。"""
    info = zf.getinfo(name)
    if info.file_size > MAX_SINGLE_FILE_BYTES:
        raise ValueError(f"XLSX 内部文件过大（>{MAX_SINGLE_FILE_BYTES} 字节）: {name}")
    return zf.read(name)


def _check_zip_safety(zf: zipfile.ZipFile) -> None:
    """检查 XLSX 压缩包防 ZIP 炸弹。"""
    total = 0
    for info in zf.infolist():
        if info.file_size > MAX_SINGLE_FILE_BYTES:
            raise ValueError(f"XLSX 内部单文件超过上限: {info.filename} ({info.file_size} bytes)")
        total += info.file_size
        if total > MAX_TOTAL_UNCOMPRESSED_BYTES:
            raise ValueError(f"XLSX 解压总大小超过上限（>{MAX_TOTAL_UNCOMPRESSED_BYTES} 字节）")


def _detect_delimiter(sample: str) -> str:
    """自动探测逗号、制表符或分号分隔符。"""
    if sample:
        try:
            dialect = csv.Sniffer().sniff(sample, delimiters=",\t;")
            return dialect.delimiter
        except csv.Error:
            pass
    counts = {",": sample.count(","), "\t": sample.count("\t"), ";": sample.count(";")}
    best = max(counts, key=lambda d: counts[d])
    return best if counts[best] > 0 else ","


def parse_csv_table(src: Path | str, *, encoding: str = "utf-8-sig") -> dict[str, Any]:
    """纯标准库解析 CSV/TSV 表格文件。"""
    path = Path(src)
    if not path.is_file():
        raise FileNotFoundError(f"未找到文件: {path}")
    content = path.read_text(encoding=encoding)
    sample = content[:4096]
    delimiter = "\t" if path.suffix.lower() == ".tsv" else _detect_delimiter(sample)

    reader = csv.reader(io.StringIO(content), delimiter=delimiter)
    non_empty_rows: list[list[str]] = []
    for row in reader:
        cleaned = [cell.strip() for cell in row]
        if any(cell != "" for cell in cleaned):
            non_empty_rows.append(cleaned)

    if not non_empty_rows:
        return {"headers": [], "rows": [], "sheet": path.stem}

    headers = non_empty_rows[0]
    width = len(headers)
    rows: list[list[str]] = []
    for row in non_empty_rows[1:]:
        if len(row) < width:
            row = row + [""] * (width - len(row))
        rows.append(row[:width] if len(row) > width else row)

    return {"headers": headers, "rows": rows, "sheet": path.stem}


def _parse_shared_strings(zf: zipfile.ZipFile) -> list[str]:
    """解析 xl/sharedStrings.xml（兼容普通 <t> 与富文本 <r><t>）。"""
    if "xl/sharedStrings.xml" not in zf.namelist():
        return []
    root = _safe_xml_fromstring(_read_zip_member(zf, "xl/sharedStrings.xml"), "xl/sharedStrings.xml")
    strings: list[str] = []
    for si in root:
        if _local_name(si.tag) != "si":
            continue
        texts: list[str] = []
        for elem in si.iter():
            if _local_name(elem.tag) == "t" and elem.text:
                texts.append(elem.text)
        strings.append("".join(texts))
    return strings


def _normalize_sheet_target(target: str) -> str:
    """归一化 workbook.xml.rels 中的工作表路径。"""
    t = target.lstrip("/")
    if not t.startswith("xl/"):
        t = f"xl/{t}"
    return t


def _locate_xlsx_sheet(
    zf: zipfile.ZipFile,
    sheet: str | int,
) -> tuple[str, str, list[str]]:
    """解析 workbook.xml 与 rels，定位目标工作表路径与全部工作表名称。"""
    names = set(zf.namelist())
    if "xl/workbook.xml" not in names:
        raise ValueError("XLSX 缺少 xl/workbook.xml")

    wb_root = _safe_xml_fromstring(_read_zip_member(zf, "xl/workbook.xml"), "xl/workbook.xml")
    rels_map: dict[str, str] = {}
    rels_path = "xl/_rels/workbook.xml.rels"
    if rels_path in names:
        rels_root = _safe_xml_fromstring(_read_zip_member(zf, rels_path), rels_path)
        for rel in rels_root:
            if _local_name(rel.tag) == "Relationship":
                rid = rel.attrib.get("Id", "")
                target = rel.attrib.get("Target", "")
                if rid and target:
                    rels_map[rid] = _normalize_sheet_target(target)

    sheet_entries: list[tuple[str, str]] = []
    for elem in wb_root.iter():
        if _local_name(elem.tag) != "sheet":
            continue
        s_name = elem.attrib.get("name", "")
        rid = ""
        for k, v in elem.attrib.items():
            if _local_name(k) == "id":
                rid = v
                break
        target = rels_map.get(rid, f"xl/worksheets/sheet{len(sheet_entries) + 1}.xml")
        sheet_entries.append((s_name, target))

    if not sheet_entries:
        raise ValueError("XLSX 中未找到任何工作表")

    available_sheets = [entry[0] for entry in sheet_entries]
    if isinstance(sheet, int):
        if sheet < 0 or sheet >= len(sheet_entries):
            raise ValueError(f"工作表索引越界: sheet={sheet}（共 {len(sheet_entries)} 张）")
        chosen_name, chosen_target = sheet_entries[sheet]
    else:
        found: tuple[str, str] | None = None
        for s_name, s_target in sheet_entries:
            if s_name == sheet:
                found = (s_name, s_target)
                break
        if found is None:
            if sheet.isdigit():
                idx = int(sheet)
                if 0 <= idx < len(sheet_entries):
                    found = sheet_entries[idx]
        if found is None:
            raise ValueError(f"未找到工作表 {sheet!r}，可用工作表: {available_sheets}")
        chosen_name, chosen_target = found

    if chosen_target not in names:
        raise ValueError(f"未找到工作表 XML 成员: {chosen_target}")
    return chosen_name, chosen_target, available_sheets


def parse_xlsx_table(src: Path | str, *, sheet: str | int = 0) -> dict[str, Any]:
    """纯标准库解析 XLSX 工作表。"""
    path = Path(src)
    if not path.is_file():
        raise FileNotFoundError(f"未找到文件: {path}")

    with zipfile.ZipFile(path, "r") as zf:
        _check_zip_safety(zf)
        shared_strings = _parse_shared_strings(zf)
        sheet_name, sheet_path, available_sheets = _locate_xlsx_sheet(zf, sheet)
        ws_root = _safe_xml_fromstring(_read_zip_member(zf, sheet_path), sheet_path)

    raw_rows: list[list[str]] = []
    max_col = 0

    for row_elem in ws_root.iter():
        if _local_name(row_elem.tag) != "row":
            continue
        row_cells: dict[int, str] = {}
        fallback_col = 0
        for c_elem in row_elem:
            if _local_name(c_elem.tag) != "c":
                continue
            ref = c_elem.attrib.get("r", "")
            match = _CELL_REF_RE.match(ref)
            if match:
                col_idx = _col_letters_to_index(match.group(1))
            else:
                col_idx = fallback_col
            fallback_col = col_idx + 1

            cell_type = c_elem.attrib.get("t", "")
            val_text = ""
            if cell_type == "inlineStr":
                texts = [t.text for t in c_elem.iter() if _local_name(t.tag) == "t" and t.text]
                val_text = "".join(texts)
            else:
                v_elem = None
                for child in c_elem:
                    if _local_name(child.tag) == "v":
                        v_elem = child
                        break
                raw_val = v_elem.text if (v_elem is not None and v_elem.text is not None) else ""
                if cell_type == "s":
                    try:
                        s_idx = int(raw_val)
                        val_text = shared_strings[s_idx] if 0 <= s_idx < len(shared_strings) else ""
                    except ValueError:
                        val_text = ""
                elif cell_type == "b":
                    val_text = "TRUE" if raw_val == "1" else "FALSE"
                else:
                    val_text = raw_val

            row_cells[col_idx] = val_text.strip()
            if col_idx + 1 > max_col:
                max_col = col_idx + 1

        if any(v != "" for v in row_cells.values()):
            row_list = [row_cells.get(i, "") for i in range(max_col)]
            raw_rows.append(row_list)

    if not raw_rows:
        return {
            "headers": [],
            "rows": [],
            "sheet": sheet_name,
            "available_sheets": available_sheets,
        }

    # 统一补齐空单元格列宽
    normalized_rows = [r + [""] * (max_col - len(r)) for r in raw_rows]
    headers = normalized_rows[0]
    rows = normalized_rows[1:]
    return {
        "headers": headers,
        "rows": rows,
        "sheet": sheet_name,
        "available_sheets": available_sheets,
    }


def parse_tabular_file(src: Path | str, *, sheet: str | int = 0) -> dict[str, Any]:
    """按文件后缀自动分派解析 .csv/.tsv 或 .xlsx。"""
    path = Path(src)
    suffix = path.suffix.lower()
    if suffix in (".csv", ".tsv"):
        return parse_csv_table(path)
    if suffix == ".xlsx":
        return parse_xlsx_table(path, sheet=sheet)
    raise ValueError(f"不支持的文件格式: {suffix}（仅支持 .csv / .tsv / .xlsx）")


def _column_numeric_stats(rows: list[list[str]], col_idx: int) -> tuple[list[float], int, int]:
    """统计指定列的数值列表、有效数值计数与百分号计数。"""
    vals: list[float] = []
    pct_count = 0
    non_empty = 0
    for row in rows:
        if col_idx >= len(row):
            continue
        raw = row[col_idx].strip()
        if not raw:
            continue
        non_empty += 1
        num, has_pct = _parse_number(raw)
        if num is not None:
            vals.append(num)
            if has_pct:
                pct_count += 1
    return vals, non_empty, pct_count


def infer_chart_kind(
    headers: list[str],
    rows: list[list[str]],
    requested: str = "auto",
) -> str:
    """根据表头与数据特征自动推断最合适的 yf-ppt 图表类型。"""
    req = (requested or "auto").strip().lower()
    if req != "auto":
        if req not in SUPPORTED_CHART_KINDS:
            raise ValueError(f"不支持的图表类型: {requested!r}（可选: {sorted(SUPPORTED_CHART_KINDS)}）")
        return req

    if not headers or not rows:
        return "column"

    col_count = len(headers)
    first_col_vals = [r[0].strip() for r in rows if r and r[0].strip()]

    # 甘特图：表头同时含开始与结束语义
    has_start = any(_START_HEADER_RE.search(h) for h in headers)
    has_end = any(_END_HEADER_RE.search(h) for h in headers)
    if has_start and has_end:
        return "gantt"

    # 桑基流向图：3 列，含 source/target 表头语义且第 3 列全为正数
    if col_count >= 3 and len(rows) >= 2:
        has_src = _SOURCE_HEADER_RE.search(headers[0]) is not None
        has_tgt = _TARGET_HEADER_RE.search(headers[1]) is not None
        if has_src and has_tgt:
            vals_v, non_empty_v, _ = _column_numeric_stats(rows, 2)
            if non_empty_v > 0 and len(vals_v) == non_empty_v and all(v > 0 for v in vals_v):
                return "sankey"

    # 漏斗图：2 列，首列含漏斗阶段词且数值单调非增
    if col_count == 2 and len(first_col_vals) >= 2:
        stage_hits = sum(1 for v in first_col_vals if _FUNNEL_STAGE_RE.search(v))
        nums, _, _ = _column_numeric_stats(rows, 1)
        if stage_hits >= max(2, len(first_col_vals) // 2) and len(nums) == len(first_col_vals):
            if all(nums[i] >= nums[i + 1] for i in range(len(nums) - 1)):
                return "funnel"

    # 统计第 2..N 列是否为纯数值列
    numeric_col_indices: list[int] = []
    pct_col_flags: dict[int, bool] = {}
    for c_idx in range(1, col_count):
        vals, non_empty, pct_count = _column_numeric_stats(rows, c_idx)
        if non_empty > 0 and len(vals) / non_empty >= 0.7:
            numeric_col_indices.append(c_idx)
            pct_col_flags[c_idx] = (pct_count > len(vals) / 2) or bool(_PCT_HEADER_RE.search(headers[c_idx]))

    # 时间序列特征
    time_hits = sum(1 for v in first_col_vals if _TIME_TOKEN_RE.search(v))
    is_time_axis = bool(first_col_vals) and (time_hits / len(first_col_vals) >= 0.6)
    if is_time_axis and 1 <= len(numeric_col_indices) <= 2:
        if len(numeric_col_indices) == 2:
            c1, c2 = numeric_col_indices[0], numeric_col_indices[1]
            if not pct_col_flags[c1] and pct_col_flags[c2]:
                return "combo"
        return "line"

    # 多维雷达图：首列表头命中维度评测词，4–8 行且 1–3 个数值列
    if _RADAR_DIM_HEADER_RE.search(headers[0]) and 3 <= len(rows) <= 8 and 1 <= len(numeric_col_indices) <= 3:
        return "radar"

    # 矩阵数据：热力图或横向条形图
    if len(numeric_col_indices) >= 3:
        return "heatmap" if len(rows) >= 3 else "bar"

    return "column"


def _infer_unit(headers: list[str], rows: list[list[str]], col_indices: list[int], explicit: str) -> str:
    """若用户未指定单位，多数值带百分号时自动推导 unit='%'。"""
    if explicit:
        return explicit
    total_vals = 0
    total_pct = 0
    for c_idx in col_indices:
        vals, _, pct_count = _column_numeric_stats(rows, c_idx)
        total_vals += len(vals)
        total_pct += pct_count
    if total_vals > 0 and total_pct / total_vals >= 0.5:
        return "%"
    if col_indices and len(col_indices) == 1 and _PCT_HEADER_RE.search(headers[col_indices[0]]):
        return "%"
    return ""


def _build_value_bindings(chart_id: str, values: list[float], labels: list[str]) -> list[dict[str, Any]]:
    """生成可用于正文 data-yf-value 绑定的摘要键值对。"""
    if not values:
        return []
    peak_val = max(values)
    peak_idx = values.index(peak_val)
    bindings: list[dict[str, Any]] = [
        {"key": f"{chart_id}.first", "label": labels[0] if labels else "首值", "value": values[0]},
        {"key": f"{chart_id}.last", "label": labels[-1] if labels else "终值", "value": values[-1]},
        {"key": f"{chart_id}.peak", "label": labels[peak_idx] if peak_idx < len(labels) else "峰值", "value": peak_val},
        {"key": f"{chart_id}.total", "label": "合计", "value": round(sum(values), 4)},
    ]
    return bindings


def table_to_chart_spec(
    table: dict[str, Any],
    *,
    chart_id: str = "chart-data-01",
    kind: str = "auto",
    title: str = "",
    unit: str = "",
) -> dict[str, Any]:
    """将解析后的表格转为可直接写入 yf-deck.json 的图表规范包。"""
    headers: list[str] = list(table.get("headers") or [])
    rows: list[list[str]] = list(table.get("rows") or [])
    if not headers or not rows:
        raise ValueError("表格数据为空，无法生成图表规范")

    chart_kind = infer_chart_kind(headers, rows, requested=kind)
    final_title = title or str(table.get("sheet") or chart_id)
    categories = [r[0].strip() if r else "" for r in rows]
    numeric_cols = [c for c in range(1, len(headers))]
    final_unit = _infer_unit(headers, rows, numeric_cols[:1], unit)

    value_bindings: list[dict[str, Any]] = []

    if chart_kind in ("column", "bar", "line"):
        target_bucket = "charts"
        series_list: list[dict[str, Any]] = []
        for c_idx in numeric_cols:
            vals: list[float] = []
            for row in rows:
                num, _ = _parse_number(row[c_idx]) if c_idx < len(row) else (None, False)
                vals.append(num if num is not None else 0.0)
            series_list.append({"name": headers[c_idx], "values": vals})
        if series_list:
            value_bindings = _build_value_bindings(chart_id, series_list[0]["values"], categories)
        spec: dict[str, Any] = {
            "id": chart_id,
            "type": chart_kind,
            "title": final_title,
            "unit": final_unit,
            "categories": categories,
            "series": series_list,
        }

    elif chart_kind == "combo":
        target_bucket = "advanced_charts"
        if len(numeric_cols) < 2:
            raise ValueError("combo 组合图至少需要 2 个数值列")
        bar_col, line_col = numeric_cols[0], numeric_cols[1]
        bar_vals = [_parse_number(r[bar_col])[0] or 0.0 if bar_col < len(r) else 0.0 for r in rows]
        line_vals = [_parse_number(r[line_col])[0] or 0.0 if line_col < len(r) else 0.0 for r in rows]
        line_unit = _infer_unit(headers, rows, [line_col], "%")
        value_bindings = _build_value_bindings(chart_id, bar_vals, categories)
        spec = {
            "id": chart_id,
            "type": "combo",
            "title": final_title,
            "unit": final_unit,
            "categories": categories,
            "bar_series": {"name": headers[bar_col], "values": bar_vals},
            "line_series": {"name": headers[line_col], "values": line_vals, "unit": line_unit},
        }

    elif chart_kind == "heatmap":
        target_bucket = "advanced_charts"
        col_labels = [headers[c] for c in numeric_cols]
        matrix: list[list[float]] = []
        flat_vals: list[float] = []
        for row in rows:
            m_row: list[float] = []
            for c_idx in numeric_cols:
                num, _ = _parse_number(row[c_idx]) if c_idx < len(row) else (None, False)
                val = num if num is not None else 0.0
                m_row.append(val)
                flat_vals.append(val)
            matrix.append(m_row)
        if flat_vals:
            value_bindings = [{"key": f"{chart_id}.peak", "label": "最大值", "value": max(flat_vals)}]
        spec = {
            "id": chart_id,
            "type": "heatmap",
            "title": final_title,
            "unit": final_unit,
            "rows": categories,
            "cols": col_labels,
            "values": matrix,
        }

    elif chart_kind == "gantt":
        target_bucket = "advanced_charts"
        start_col = next((i for i, h in enumerate(headers) if _START_HEADER_RE.search(h)), 1)
        end_col = next((i for i, h in enumerate(headers) if _END_HEADER_RE.search(h)), min(2, len(headers) - 1))
        group_col = next((i for i, h in enumerate(headers) if _GROUP_HEADER_RE.search(h)), None)
        prog_col = next((i for i, h in enumerate(headers) if _PROGRESS_HEADER_RE.search(h)), None)
        tasks: list[dict[str, Any]] = []
        for row in rows:
            name = row[0].strip() if row else ""
            s_val, _ = _parse_number(row[start_col]) if start_col < len(row) else (None, False)
            e_val, _ = _parse_number(row[end_col]) if end_col < len(row) else (None, False)
            g_val = row[group_col].strip() if (group_col is not None and group_col < len(row)) else "默认"
            if prog_col is not None and prog_col < len(row):
                raw_p, p_pct = _parse_number(row[prog_col])
                if raw_p is None:
                    p_val = 1.0
                elif p_pct or raw_p > 1.0:
                    p_val = max(0.0, min(1.0, round(raw_p / 100.0, 4)))
                else:
                    p_val = max(0.0, min(1.0, round(raw_p, 4)))
            else:
                p_val = 1.0
            tasks.append(
                {
                    "name": name,
                    "start": s_val if s_val is not None else 0.0,
                    "end": e_val if e_val is not None else 0.0,
                    "group": g_val,
                    "progress": p_val,
                }
            )
        spec = {
            "id": chart_id,
            "type": "gantt",
            "title": final_title,
            "unit": unit or "周",
            "tasks": tasks,
        }

    elif chart_kind == "funnel":
        target_bucket = "advanced_charts"
        val_col = numeric_cols[0] if numeric_cols else 0
        stages: list[dict[str, Any]] = []
        vals = []
        for row in rows:
            name = row[0].strip() if row else ""
            num, _ = _parse_number(row[val_col]) if val_col < len(row) else (None, False)
            v = num if num is not None else 0.0
            stages.append({"name": name, "value": v})
            vals.append(v)
        value_bindings = _build_value_bindings(chart_id, vals, categories)
        spec = {
            "id": chart_id,
            "type": "funnel",
            "title": final_title,
            "unit": final_unit,
            "stages": stages,
        }

    elif chart_kind == "waterfall":
        target_bucket = "advanced_charts"
        val_col = numeric_cols[0] if numeric_cols else 0
        wf_items: list[dict[str, Any]] = []
        vals = []
        for idx, row in enumerate(rows):
            label = row[0].strip() if row else ""
            num, _ = _parse_number(row[val_col]) if val_col < len(row) else (None, False)
            v = num if num is not None else 0.0
            if idx == 0:
                rk = "start"
            elif idx == len(rows) - 1 or re.search(r"(合计|总计|期末|total|end)", label, re.IGNORECASE):
                rk = "total"
            else:
                rk = "delta"
            wf_items.append({"label": label, "value": v, "kind": rk})
            vals.append(v)
        value_bindings = _build_value_bindings(chart_id, vals, categories)
        spec = {
            "id": chart_id,
            "type": "waterfall",
            "title": final_title,
            "unit": final_unit,
            "items": wf_items,
        }

    elif chart_kind == "slope":
        target_bucket = "advanced_charts"
        if len(numeric_cols) < 2:
            raise ValueError("slope 斜坡图至少需要 2 个数值列")
        c0, c1 = numeric_cols[0], numeric_cols[1]
        s_items: list[dict[str, Any]] = []
        end_vals: list[float] = []
        for row in rows:
            name = row[0].strip() if row else ""
            v0 = _parse_number(row[c0])[0] if c0 < len(row) else None
            v1 = _parse_number(row[c1])[0] if c1 < len(row) else None
            s_val, e_val = v0 if v0 is not None else 0.0, v1 if v1 is not None else 0.0
            s_items.append({"name": name, "start": s_val, "end": e_val})
            end_vals.append(e_val)
        value_bindings = _build_value_bindings(chart_id, end_vals, categories)
        spec = {
            "id": chart_id,
            "type": "slope",
            "title": final_title,
            "unit": final_unit,
            "periods": [headers[c0], headers[c1]],
            "series": s_items,
        }

    elif chart_kind == "sankey":
        target_bucket = "advanced_charts"
        if len(headers) < 3:
            raise ValueError("sankey 桑基图至少需要 3 列（source, target, value）")
        src_col = next((i for i, h in enumerate(headers) if _SOURCE_HEADER_RE.search(h)), 0)
        tgt_col = next((i for i, h in enumerate(headers) if i != src_col and _TARGET_HEADER_RE.search(h)), 1)
        val_col = next((i for i in range(len(headers)) if i not in (src_col, tgt_col)), 2)
        sankey_links: list[dict[str, Any]] = []
        vals = []
        link_labels: list[str] = []
        for row in rows:
            src_name = row[src_col].strip() if src_col < len(row) else ""
            tgt_name = row[tgt_col].strip() if tgt_col < len(row) else ""
            num, _ = _parse_number(row[val_col]) if val_col < len(row) else (None, False)
            if not src_name or not tgt_name or num is None or num <= 0:
                continue
            sankey_links.append({"source": src_name, "target": tgt_name, "value": num})
            vals.append(num)
            link_labels.append(f"{src_name}→{tgt_name}")
        if not sankey_links:
            raise ValueError("sankey 桑基图未能解析出有效正数流向边")
        sankey_unit = _infer_unit(headers, rows, [val_col], unit)
        value_bindings = _build_value_bindings(chart_id, vals, link_labels)
        spec = {
            "id": chart_id,
            "type": "sankey",
            "title": final_title,
            "unit": sankey_unit,
            "links": sankey_links,
        }

    elif chart_kind == "radar":
        target_bucket = "advanced_charts"
        radar_cols = numeric_cols[:3]
        if not radar_cols:
            raise ValueError("radar 多维雷达图至少需要 1 个数值列")
        radar_series: list[dict[str, Any]] = []
        for c_idx in radar_cols:
            s_vals: list[float] = []
            for row in rows:
                num, _ = _parse_number(row[c_idx]) if c_idx < len(row) else (None, False)
                s_vals.append(max(0.0, num if num is not None else 0.0))
            radar_series.append({"name": headers[c_idx], "values": s_vals})
        if radar_series:
            value_bindings = _build_value_bindings(chart_id, radar_series[0]["values"], categories)
        spec = {
            "id": chart_id,
            "type": "radar",
            "title": final_title,
            "unit": final_unit,
            "axes": categories,
            "series": radar_series,
        }

    else:
        # dumbbell 哑铃图（2 个数值列）
        target_bucket = "advanced_charts"
        if len(numeric_cols) < 2:
            raise ValueError("dumbbell 哑铃图至少需要 2 个数值列")
        c0, c1 = numeric_cols[0], numeric_cols[1]
        d_items: list[dict[str, Any]] = []
        end_vals = []
        for row in rows:
            label = row[0].strip() if row else ""
            v0 = _parse_number(row[c0])[0] if c0 < len(row) else None
            v1 = _parse_number(row[c1])[0] if c1 < len(row) else None
            s_val, e_val = v0 if v0 is not None else 0.0, v1 if v1 is not None else 0.0
            d_items.append({"label": label, "start": s_val, "end": e_val})
            end_vals.append(e_val)
        value_bindings = _build_value_bindings(chart_id, end_vals, categories)
        spec = {
            "id": chart_id,
            "type": "dumbbell",
            "title": final_title,
            "unit": final_unit,
            "periods": [headers[c0], headers[c1]],
            "items": d_items,
        }

    return {
        "ok": True,
        "target_bucket": target_bucket,
        "chart_kind": chart_kind,
        "spec": spec,
        "value_bindings": value_bindings,
        "row_count": len(rows),
        "col_count": len(headers),
    }


def main(argv: list[str] | None = None) -> int:
    """CLI 入口。"""
    parser = argparse.ArgumentParser(
        description="将 CSV/TSV/XLSX 真实数据转换为 yf-ppt 图表规范 JSON"
    )
    parser.add_argument("input_file", help="输入 .csv / .tsv / .xlsx 文件路径")
    parser.add_argument("--sheet", default="0", help="XLSX 工作表索引（0-based）或名称")
    parser.add_argument("--kind", default="auto", help="图表类型或 auto 自动推断")
    parser.add_argument("--id", dest="chart_id", default="chart-data-01", help="图表 ID")
    parser.add_argument("--title", default="", help="图表标题")
    parser.add_argument("--unit", default="", help="数值单位")
    parser.add_argument("--out", default="", help="输出 JSON 文件路径（缺省打印到 stdout）")
    args = parser.parse_args(argv)

    sheet_arg: str | int = int(args.sheet) if str(args.sheet).isdigit() else str(args.sheet)
    try:
        table = parse_tabular_file(args.input_file, sheet=sheet_arg)
        result = table_to_chart_spec(
            table,
            chart_id=args.chart_id,
            kind=args.kind,
            title=args.title,
            unit=args.unit,
        )
    except Exception as exc:
        print(json.dumps({"ok": False, "error": str(exc)}, ensure_ascii=False, indent=2), file=sys.stderr)
        return 1

    output = json.dumps(result, ensure_ascii=False, indent=2)
    if args.out:
        Path(args.out).write_text(output + "\n", encoding="utf-8")
    else:
        print(output)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
