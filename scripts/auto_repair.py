#!/usr/bin/env python3
"""yf-ppt v4.5.0 确定性诊断报告 → 安全白名单 HTML 微修引擎。

核心约束：
1. 100% 纯 Python 标准库，支持 `python -S` 直接导入与运行；
2. 严禁篡改事实文案，仅执行安全白名单内的结构与样式微修；
3. 严禁将字号缩至 28px (14pt) 以下（标题下限 48px，正文下限 28px）；
4. 对同一文件重复运行 100% 幂等（二次运行 0 改动）。
"""

from __future__ import annotations

import argparse
import hashlib
import importlib.util
import json
import os
import re
import sys
import tempfile
from pathlib import Path
from typing import Any

SCHEMA_VERSION = "yf-auto-repair/v1"
MIN_BODY_FONT_PX = 28.0
MIN_TITLE_FONT_PX = 48.0

# 与同目录 typography.py 保持一致的单位集合（长词在前避免短前缀抢先匹配）
_ASCII_UNITS = (
    "Tbps|Gbps|Mbps|kbps|fps|GHz|MHz|kHz|Hz|ms|min|px|pt|em|rem|TB|GB|MB|KB|km|cm|mm|mg|kg|s|h|B|m|g"
)
_CJK_SYMBOL_UNITS = (
    "%|万元|亿元|小时|分钟|百分点|千瓦时|平方公里|平方米|"
    "年|月|日|天|时|分|秒|人|次|个|项|页|元|倍|名|位|席|条|类|套|支|家|篇|幅|种|组|份|"
    "‰|℃|°"
)
_UNIT_PATTERN = rf"(?:(?:{_ASCII_UNITS})(?![A-Za-z])|(?:{_CJK_SYMBOL_UNITS}))"
_NUMBER_PATTERN = r"(?<![A-Za-z0-9_.-])(?:\d+(?:,\d{3})*(?:\.\d+)?|\d+(?:\.\d+)?)"

# 匹配数字与单位之间夹着显式 <br> 的片段
_NUM_BR_UNIT_RE = re.compile(
    rf"({_NUMBER_PATTERN})[ \t\r\n]*<br\s*/?>[ \t\r\n]*({_UNIT_PATTERN})",
    re.IGNORECASE,
)

# 轻量回退：匹配纯文本中的数字+单位组合
_NUM_UNIT_PLAIN_RE = re.compile(
    rf"({_NUMBER_PATTERN})([ \t]*)({_UNIT_PATTERN})"
)

# HTML 保护区域（注释、script、style、svg、pre、code）
_PROTECTED_BLOCK_RE = re.compile(
    r"(<!--[\s\S]*?-->"
    r"|<script\b[^>]*>[\s\S]*?</script\s*>"
    r"|<style\b[^>]*>[\s\S]*?</style\s*>"
    r"|<svg\b[^>]*>[\s\S]*?</svg\s*>"
    r"|<pre\b[^>]*>[\s\S]*?</pre\s*>"
    r"|<code\b[^>]*>[\s\S]*?</code\s*>)",
    re.IGNORECASE,
)

# 已施加 yf-nowrap 保护的 span 片段
_EXISTING_NOWRAP_RE = re.compile(
    r'(<span\b[^>]*\bclass\s*=\s*["\'][^"\']*\byf-nowrap\b[^"\']*["\'][^>]*>[\s\S]*?</span\s*>)',
    re.IGNORECASE,
)

_NON_BR_TAG_RE = re.compile(r"(<(?!br\b)[^>]*>)", re.IGNORECASE)
_ANY_TAG_RE = re.compile(r"(<[^>]+>)")
_BR_TAG_RE = re.compile(r"<br\s*/?>", re.IGNORECASE)
_NOWRAP_COUNT_RE = re.compile(
    r'<span\b[^>]*\bclass\s*=\s*["\'][^"\']*\byf-nowrap\b[^"\']*["\']',
    re.IGNORECASE,
)

# 孤字检测：候选标题标签（h1/h2 或带 title/headline/hero-title 类名的标签）
_HEADING_CANDIDATE_RE = re.compile(
    r"<(?P<tag>h1|h2|h3|h4|div|p|span|header)(?P<attrs>\b[^>]*)>(?P<inner>[\s\S]*?)</(?P=tag)\s*>",
    re.IGNORECASE,
)
_TITLE_CLASS_RE = re.compile(
    r'\bclass\s*=\s*["\'][^"\']*(?:hero-title|headline|title)[^"\']*["\']',
    re.IGNORECASE,
)
_CJK_CHAR_RE = re.compile(r"[\u4e00-\u9fff]")
_TRAILING_PUNCT = "。！？，、；：…—·）》」』】\"'”’.,!?;:)]} "
_OPENING_PUNCT = set("《「『（(“[【")
_CLOSING_PUNCT = set("》」』）)”],.;:!?。，、；：！？】")

# 压图对比度遮罩相关正则
_SCRIM_ELEM_RE = re.compile(
    r"<(?P<tag>[a-zA-Z][a-zA-Z0-9:-]*)(?P<attrs>\b[^>]*)>",
    re.IGNORECASE,
)
_SCRIM_CLASS_OR_ATTR_RE = re.compile(
    r'(?:\bclass\s*=\s*["\'][^"\']*(?:scrim|veil|vignette|overlay|dim)[^"\']*["\']'
    r'|\bdata-yf-(?:auto-)?scrim\b)',
    re.IGNORECASE,
)
_STYLE_ATTR_RE = re.compile(
    r'(\bstyle\s*=\s*)(["\'])([\s\S]*?)\2',
    re.IGNORECASE,
)
_STYLE_BLOCK_RE = re.compile(
    r"(<style\b[^>]*>)([\s\S]*?)(</style\s*>)",
    re.IGNORECASE,
)
_CSS_RULE_RE = re.compile(r"([^{}]+)(\{[^{}]*\})")
_SCRIM_SELECTOR_RE = re.compile(
    r"(?:\.(?:scrim|veil|vignette|overlay|dim|yf-auto-scrim)\b|\[data-yf-(?:auto-)?scrim)",
    re.IGNORECASE,
)
_RGBA_RE = re.compile(
    r"rgba\(\s*(\d{1,3})\s*,\s*(\d{1,3})\s*,\s*(\d{1,3})\s*,\s*([0-9]*\.?[0-9]+)\s*\)",
    re.IGNORECASE,
)
_DARK_THEME_HINT_RE = re.compile(
    r"(?:(?:^|[;\s{])color\s*:\s*(?:#fff\b|#ffffff\b|#f[0-9a-f]{5}\b|#e[0-9a-f]{5}\b|rgba\(\s*255\b)"
    r"|theme-dark|obsidian|cinema-dusk|dusk)",
    re.IGNORECASE,
)
_IMG_TAG_RE = re.compile(r"<img\b[^>]*>", re.IGNORECASE)
_BG_IMAGE_HINT_RE = re.compile(r"(?:<img\b|background-image\s*:)", re.IGNORECASE)
_FULLBLEED_IMG_HINT_RE = re.compile(
    r"(?:bg|background|hero|cover|full|inset\s*:\s*0|object-fit\s*:\s*cover|width\s*:\s*100%)",
    re.IGNORECASE,
)
_TOP_CONTAINER_RE = re.compile(
    r"(?:<section\b[^>]*>|<div\b[^>]*\bclass\s*=\s*[\"'][^\"']*\bslide\b[^\"']*[\"'][^>]*>)",
    re.IGNORECASE,
)
_BODY_OPEN_RE = re.compile(r"<body\b[^>]*>", re.IGNORECASE)
_PIXEL_FAIL_MARKER_RE = re.compile(
    r"\n?<!--\s*yf-auto-repair:pixel_fail:([0-9a-f]{12})\s*-->"
)

# 排版溢出微调相关正则
_INLINE_FONT_TAG_RE = re.compile(
    r"<(?P<tag>[a-zA-Z][a-zA-Z0-9:-]*)(?P<attrs>\b[^>]*\bstyle\s*=\s*(?P<q>[\"'])[^\"']*font-size\s*:\s*[\d.]+\s*px[^\"']*(?P=q)[^>]*)>",
    re.IGNORECASE,
)
_FONT_SIZE_PX_RE = re.compile(
    r"(\bfont-size\s*:\s*)(\d+(?:\.\d+)?)(\s*px\b)",
    re.IGNORECASE,
)
_UNITLESS_LINE_HEIGHT_RE = re.compile(
    r"(\bline-height\s*:\s*)(\d+(?:\.\d+)?)(\s*(?:;|$))",
    re.IGNORECASE,
)
_TUNED_ATTR_RE = re.compile(r'\bdata-yf-tuned\s*=\s*["\']1["\']', re.IGNORECASE)
_OVERFLOW_PAGE_TEXT_RE = re.compile(
    r"(?:(?:s|slide[-_\s]?|page[-_\s#]?)\s*0*(\d+)|第\s*0*(\d+)\s*页)",
    re.IGNORECASE,
)


def _read_json_safe(path: Path) -> dict[str, Any]:
    """容错读取 JSON 文件；不存在或解析失败时返回空字典。"""
    if not path.is_file():
        return {}
    try:
        raw = path.read_text(encoding="utf-8-sig")
        data = json.loads(raw)
        return data if isinstance(data, dict) else {}
    except (OSError, ValueError, TypeError):
        return {}


def _parse_page_int(value: Any) -> int | None:
    """尽量将页码字段转为正整数，无效时返回 None。"""
    if isinstance(value, bool) or value is None:
        return None
    if isinstance(value, int):
        return value if value >= 1 else None
    if isinstance(value, str):
        text = value.strip()
        if text.isdigit():
            num = int(text)
            return num if num >= 1 else None
        match = _OVERFLOW_PAGE_TEXT_RE.search(text)
        if match:
            digits = match.group(1) or match.group(2)
            if digits and digits.isdigit():
                num = int(digits)
                return num if num >= 1 else None
    return None


def _safe_resolve_under(base_dir: Path, target_path: Path | str) -> Path:
    """目录穿越防护：解析目标路径并强制校验其位于 base_dir 目录之内。"""
    base = base_dir.resolve()
    raw = Path(target_path)
    resolved = (base / raw).resolve() if not raw.is_absolute() else raw.resolve()
    try:
        resolved.relative_to(base)
    except ValueError as exc:
        raise ValueError(f"路径越界，拒绝访问目录外文件: {target_path}") from exc
    return resolved


def _extract_overflow_pages(report: dict[str, Any]) -> list[int]:
    """从报告的 pages / warnings / errors / quality 中提取溢出页码集合。"""
    pages_set: set[int] = set()

    quality = report.get("quality")
    if isinstance(quality, dict):
        raw_overflow = quality.get("overflow_pages")
        if isinstance(raw_overflow, list):
            for item in raw_overflow:
                page = _parse_page_int(item)
                if page is not None:
                    pages_set.add(page)

    pages_list = report.get("pages")
    if isinstance(pages_list, list):
        for idx, entry in enumerate(pages_list, start=1):
            if not isinstance(entry, dict):
                continue
            page = (
                _parse_page_int(entry.get("page"))
                or _parse_page_int(entry.get("slide"))
                or _parse_page_int(entry.get("page_num"))
                or _parse_page_int(entry.get("page_number"))
                or idx
            )
            overflow_flag = False
            if entry.get("overflow") or entry.get("has_overflow"):
                overflow_flag = True
            elif isinstance(entry.get("overflow_px"), (int, float)) and entry["overflow_px"] > 0:
                overflow_flag = True
            elif isinstance(entry.get("status"), str) and "overflow" in entry["status"].lower():
                overflow_flag = True
            else:
                for key in ("warnings", "errors", "issues"):
                    sub = entry.get(key)
                    if sub and ("overflow" in str(sub).lower() or "溢出" in str(sub)):
                        overflow_flag = True
                        break
            if overflow_flag and page >= 1:
                pages_set.add(page)

    for bucket_key in ("warnings", "errors"):
        bucket = report.get(bucket_key)
        if not isinstance(bucket, list):
            continue
        for item in bucket:
            if isinstance(item, dict):
                text_blob = " ".join(
                    str(item.get(k, "")) for k in ("code", "kind", "type", "message", "msg")
                )
                if "overflow" in text_blob.lower() or "溢出" in text_blob:
                    page = (
                        _parse_page_int(item.get("page"))
                        or _parse_page_int(item.get("slide"))
                        or _parse_page_int(text_blob)
                    )
                    if page is not None:
                        pages_set.add(page)
            elif isinstance(item, str):
                if "overflow" in item.lower() or "溢出" in item:
                    for match in _OVERFLOW_PAGE_TEXT_RE.finditer(item):
                        digits = match.group(1) or match.group(2)
                        if digits and digits.isdigit():
                            num = int(digits)
                            if num >= 1:
                                pages_set.add(num)

    return sorted(pages_set)


def load_repair_inputs(
    deck_dir: Path | str,
    *,
    report_path: Path | str | None = None,
    visual_audit_path: Path | str | None = None,
) -> dict[str, Any]:
    """读取诊断报告与视觉审计结果，汇总为统一的修复输入字典。"""
    deck_path = Path(deck_dir).resolve()
    resolved_report = (
        Path(report_path).resolve()
        if report_path is not None
        else (deck_path / "dist" / "deck.first-draft.json")
    )
    resolved_visual = (
        Path(visual_audit_path).resolve()
        if visual_audit_path is not None
        else (deck_path / "dist" / "visual-audit" / "visual-audit.json")
    )

    report = _read_json_safe(resolved_report)
    visual_audit = _read_json_safe(resolved_visual)

    quality = report.get("quality") if isinstance(report.get("quality"), dict) else {}

    typo_notes = quality.get("typography_notes")
    raw_typo_issues = (
        typo_notes.get("issues") if isinstance(typo_notes, dict) else []
    )
    typography_issues: list[dict[str, Any]] = [
        dict(item) for item in raw_typo_issues if isinstance(item, dict)
    ] if isinstance(raw_typo_issues, list) else []

    raw_bg_risks = quality.get("background_risks")
    background_risks: list[dict[str, Any]] = [
        dict(item) for item in raw_bg_risks if isinstance(item, dict)
    ] if isinstance(raw_bg_risks, list) else []

    raw_overlaps = quality.get("layout_overlaps")
    layout_overlaps: list[dict[str, Any]] = [
        dict(item) for item in raw_overlaps if isinstance(item, dict)
    ] if isinstance(raw_overlaps, list) else []

    overflow_pages = _extract_overflow_pages(report)

    # 提取 pixel_contrast.failed_items（兼容 visual-audit.json 与 pixel_contrast.py 顶层输出）
    raw_visual_failed: list[Any] = []
    if isinstance(visual_audit.get("failed_items"), list):
        raw_visual_failed = visual_audit["failed_items"]
    else:
        aesthetic = visual_audit.get("aesthetic_audit")
        if isinstance(aesthetic, dict):
            pixel_contrast = aesthetic.get("pixel_contrast")
            if isinstance(pixel_contrast, dict) and isinstance(
                pixel_contrast.get("failed_items"), list
            ):
                raw_visual_failed = pixel_contrast["failed_items"]
        elif isinstance(visual_audit.get("pixel_contrast"), dict):
            pc = visual_audit["pixel_contrast"]
            if isinstance(pc.get("failed_items"), list):
                raw_visual_failed = pc["failed_items"]

    # 合并 background_risks 中 status == "pixel_fail" 与 visual_audit failed_items，按 page 去重保序
    pixel_fail_items: list[dict[str, Any]] = []
    seen_pages: set[int] = set()

    def _append_pixel_fail(item: dict[str, Any]) -> None:
        page = (
            _parse_page_int(item.get("page"))
            or _parse_page_int(item.get("slide"))
            or _parse_page_int(item.get("file"))
        )
        if page is None:
            return
        if page in seen_pages:
            return
        seen_pages.add(page)
        normalized = dict(item)
        normalized["page"] = page
        pixel_fail_items.append(normalized)

    for risk in background_risks:
        if str(risk.get("status", "")).strip().lower() == "pixel_fail":
            _append_pixel_fail(risk)

    for item in raw_visual_failed:
        if isinstance(item, dict):
            _append_pixel_fail(item)

    return {
        "report_path": str(resolved_report),
        "report_loaded": bool(report),
        "visual_audit_path": str(resolved_visual),
        "visual_audit_loaded": bool(visual_audit),
        "typography_issues": typography_issues,
        "background_risks": background_risks,
        "layout_overlaps": layout_overlaps,
        "overflow_pages": overflow_pages,
        "pixel_fail_items": pixel_fail_items,
    }


def _load_sibling_typography() -> Any | None:
    """尝试加载同目录 typography.py，失败时返回 None。"""
    if __package__:
        try:
            from . import typography as sibling_mod  # type: ignore[no-redef]
            if hasattr(sibling_mod, "apply_cjk_optical_breaks"):
                return sibling_mod
        except Exception:
            pass

    typo_path = Path(__file__).resolve().parent / "typography.py"
    if not typo_path.is_file():
        return None
    try:
        mod_name = "_yf_sibling_typography"
        cached = sys.modules.get(mod_name)
        if cached is not None and hasattr(cached, "apply_cjk_optical_breaks"):
            return cached
        spec = importlib.util.spec_from_file_location(mod_name, typo_path)
        if spec is None or spec.loader is None:
            return None
        mod = importlib.util.module_from_spec(spec)
        sys.modules[mod_name] = mod
        spec.loader.exec_module(mod)
        if hasattr(mod, "apply_cjk_optical_breaks"):
            return mod
    except Exception:
        return None
    return None


def _fallback_apply_nowrap(html_src: str) -> str:
    """内置轻量数字+单位防折行保护（跳过保护区域与已有 yf-nowrap，保证幂等）。"""
    parts = _PROTECTED_BLOCK_RE.split(html_src)
    rebuilt: list[str] = []

    for idx, part in enumerate(parts):
        if idx % 2 == 1:
            rebuilt.append(part)
            continue

        # 先跳过已有的 <span class="...yf-nowrap...">...</span>
        nowrap_parts = _EXISTING_NOWRAP_RE.split(part)
        out_sub: list[str] = []
        for n_idx, sub in enumerate(nowrap_parts):
            if n_idx % 2 == 1:
                out_sub.append(sub)
                continue
            tag_parts = _ANY_TAG_RE.split(sub)
            for t_idx, token in enumerate(tag_parts):
                if t_idx % 2 == 1:
                    out_sub.append(token)
                else:
                    wrapped = _NUM_UNIT_PLAIN_RE.sub(
                        lambda m: f'<span class="yf-nowrap">{m.group(1)}{m.group(2)}{m.group(3)}</span>',
                        token,
                    )
                    out_sub.append(wrapped)
        rebuilt.append("".join(out_sub))

    return "".join(rebuilt)


def repair_num_unit_split_html(html_src: str) -> tuple[str, int]:
    """清理数字与单位间的显式 <br> 并施加 yf-nowrap 防拆行保护。"""
    br_changes = 0
    parts = _PROTECTED_BLOCK_RE.split(html_src)
    cleaned_parts: list[str] = []

    def _join_num_unit(match: re.Match[str]) -> str:
        num = match.group(1)
        unit = match.group(2)
        # 英文单位保留单个空格，中文与符号单位紧贴数字
        if unit and unit[0].isascii() and unit[0].isalpha():
            return f"{num} {unit}"
        return f"{num}{unit}"

    for idx, part in enumerate(parts):
        if idx % 2 == 1:
            cleaned_parts.append(part)
            continue
        # 将非 <br> 标签拆开，仅在“纯文本 + <br>”段内替换，避免误伤属性
        sub_parts = _NON_BR_TAG_RE.split(part)
        new_sub: list[str] = []
        for s_idx, token in enumerate(sub_parts):
            if s_idx % 2 == 1:
                new_sub.append(token)
            else:
                replaced, count = _NUM_BR_UNIT_RE.subn(_join_num_unit, token)
                br_changes += count
                new_sub.append(replaced)
        cleaned_parts.append("".join(new_sub))

    updated = "".join(cleaned_parts)
    before_nowrap_count = len(_NOWRAP_COUNT_RE.findall(updated))

    typo_mod = _load_sibling_typography()
    if typo_mod is not None:
        try:
            protected = typo_mod.apply_cjk_optical_breaks(updated, mode="html")
            if isinstance(protected, str):
                updated = protected
            else:
                updated = _fallback_apply_nowrap(updated)
        except Exception:
            updated = _fallback_apply_nowrap(updated)
    else:
        updated = _fallback_apply_nowrap(updated)

    if updated == html_src:
        return html_src, 0

    after_nowrap_count = len(_NOWRAP_COUNT_RE.findall(updated))
    nowrap_added = max(0, after_nowrap_count - before_nowrap_count)
    total_changes = br_changes + nowrap_added
    if total_changes == 0:
        total_changes = 1
    return updated, total_changes


def _normalize_text_for_match(text: str) -> str:
    """去除 HTML 标签、空白与孤字 sample 分隔斜杠以便比对。"""
    plain = _ANY_TAG_RE.sub("", text)
    return re.sub(r"[\s/]+", "", plain)


def _compute_safe_shift_index(left_text: str, shift: int = 2) -> int | None:
    """计算将 <br> 向左移动 shift 个字符的安全切分位点，避免拆断英文/数字与标点。"""
    length = len(left_text)
    if length <= shift + 1:
        return None
    idx = length - shift

    # 避开拆断连续英文或数字
    while (
        idx > 0
        and left_text[idx - 1].isascii()
        and left_text[idx - 1].isalnum()
        and left_text[idx].isascii()
        and left_text[idx].isalnum()
    ):
        idx -= 1

    # 避免行尾遗留开引号/开括号，或下移行首出现闭标点
    while idx > 0 and (
        left_text[idx - 1] in _OPENING_PUNCT or left_text[idx] in _CLOSING_PUNCT
    ):
        idx -= 1

    if idx < 2 or idx >= length:
        return None
    return idx


def _try_fix_heading_inner(inner_html: str) -> tuple[str, str, str] | None:
    """尝试对仅含纯文本与单个显式 <br> 的标题内部进行安全孤字修复。"""
    br_matches = list(_BR_TAG_RE.finditer(inner_html))
    if len(br_matches) != 1:
        return None

    br_match = br_matches[0]
    left_raw = inner_html[: br_match.start()]
    br_tag = br_match.group(0)
    right_raw = inner_html[br_match.end() :]

    # 严禁修改含任何嵌套子标签的标题，避免破坏局部样式
    if "<" in left_raw or ">" in left_raw or "<" in right_raw or ">" in right_raw:
        return None

    leading_ws_len = len(left_raw) - len(left_raw.lstrip())
    trailing_ws_len = len(right_raw) - len(right_raw.rstrip())
    leading_ws = left_raw[:leading_ws_len]
    trailing_ws = right_raw[len(right_raw) - trailing_ws_len :] if trailing_ws_len else ""

    left_trimmed = left_raw.strip()
    right_trimmed = right_raw.strip()
    if not left_trimmed or not right_trimmed:
        return None

    right_core = right_trimmed.rstrip(_TRAILING_PUNCT)
    left_cjk = len(_CJK_CHAR_RE.findall(left_trimmed))
    right_cjk = len(_CJK_CHAR_RE.findall(right_core))

    if not (1 <= right_cjk <= 2 and len(right_core) <= 3 and left_cjk >= 4):
        return None

    before_repr = f"{left_trimmed}{br_tag}{right_trimmed}"
    total_cjk = left_cjk + right_cjk

    if total_cjk <= 14:
        # 合并为单行（若拼接处两侧同为英文/数字则补空格）
        joiner = (
            " "
            if (
                left_trimmed[-1].isascii()
                and left_trimmed[-1].isalnum()
                and right_trimmed[0].isascii()
                and right_trimmed[0].isalnum()
            )
            else ""
        )
        merged = f"{left_trimmed}{joiner}{right_trimmed}"
        return f"{leading_ws}{merged}{trailing_ws}", before_repr, merged

    shift_idx = _compute_safe_shift_index(left_trimmed, shift=2)
    if shift_idx is None:
        return None

    new_left = left_trimmed[:shift_idx].rstrip()
    moved = left_trimmed[shift_idx:].lstrip()
    joiner = (
        " "
        if (
            moved
            and moved[-1].isascii()
            and moved[-1].isalnum()
            and right_trimmed[0].isascii()
            and right_trimmed[0].isalnum()
        )
        else ""
    )
    new_right = f"{moved}{joiner}{right_trimmed}"
    new_right_core = new_right.rstrip(_TRAILING_PUNCT)
    # 校验移动后确实脱离孤字状态，保证二次运行幂等
    if len(_CJK_CHAR_RE.findall(new_right_core)) <= 2 and len(new_right_core) <= 3:
        return None

    after_repr = f"{new_left}{br_tag}{new_right}"
    return f"{leading_ws}{after_repr}{trailing_ws}", before_repr, after_repr


def repair_cjk_widow_html(
    html_src: str, sample: str = ""
) -> tuple[str, dict[str, Any]]:
    """安全修复标题中由单个显式 <br> 引起的中文末行孤字。"""
    sample_norm = _normalize_text_for_match(sample) if sample else ""

    # 收集所有保护区域区间，避免误改注释或代码块
    protected_spans = [m.span() for m in _PROTECTED_BLOCK_RE.finditer(html_src)]

    def _in_protected(start: int, end: int) -> bool:
        for p_start, p_end in protected_spans:
            if start < p_end and end > p_start:
                return True
        return False

    candidates: list[re.Match[str]] = []
    for match in _HEADING_CANDIDATE_RE.finditer(html_src):
        if _in_protected(match.start(), match.end()):
            continue
        tag_name = match.group("tag").lower()
        attrs = match.group("attrs") or ""
        if tag_name in ("h1", "h2") or _TITLE_CLASS_RE.search(attrs):
            candidates.append(match)

    # 若提供 sample，优先匹配命中 sample 的标题候选
    if sample_norm:
        matched_sample_candidates = [
            m
            for m in candidates
            if sample_norm in _normalize_text_for_match(m.group("inner"))
            or _normalize_text_for_match(m.group("inner")) in sample_norm
        ]
        ordered_candidates = matched_sample_candidates if matched_sample_candidates else candidates
    else:
        ordered_candidates = candidates

    for match in ordered_candidates:
        fixed = _try_fix_heading_inner(match.group("inner"))
        if fixed is None:
            continue
        new_inner, before_repr, after_repr = fixed
        inner_start, inner_end = match.span("inner")
        new_html = html_src[:inner_start] + new_inner + html_src[inner_end:]
        return new_html, {
            "status": "applied",
            "before": before_repr,
            "after": after_repr,
        }

    if sample_norm:
        return html_src, {
            "status": "skipped_manual",
            "reason": "未定位到安全显式 <br> 孤字，建议人工微调标题断行或语序",
        }
    return html_src, {"status": "already_clean"}


def _bump_rgba_in_css(
    css_text: str, step_alpha: float, max_alpha: float
) -> tuple[str, int, int]:
    """递增 CSS 文本中非零 alpha（0.08 <= a < max_alpha），返回 (新文本, 变更数, 命中总rgba数)。"""
    bumped = 0
    seen_nonzero = 0

    def _replace(match: re.Match[str]) -> str:
        nonlocal bumped, seen_nonzero
        r, g, b, a_str = match.group(1), match.group(2), match.group(3), match.group(4)
        try:
            alpha = float(a_str)
        except ValueError:
            return match.group(0)
        if alpha < 0.08:
            return match.group(0)
        seen_nonzero += 1
        if alpha >= max_alpha:
            return match.group(0)
        new_alpha = min(max_alpha, round(alpha + step_alpha, 2))
        bumped += 1
        return f"rgba({r}, {g}, {b}, {new_alpha:.2f})"

    updated = _RGBA_RE.sub(_replace, css_text)
    return updated, bumped, seen_nonzero


def repair_pixel_contrast_html(
    html_src: str,
    *,
    step_alpha: float = 0.14,
    max_alpha: float = 0.88,
) -> tuple[str, dict[str, Any]]:
    """针对 pixel_fail 页自动加固压图遮罩对比度，不移动任何文字位置。"""
    total_bumped = 0
    total_seen_nonzero = 0
    found_scrim_target = False

    # 情况 A：检查现有遮罩元素内联 style 与 <style> 中的遮罩规则
    parts = _PROTECTED_BLOCK_RE.split(html_src)
    rebuilt_parts: list[str] = []

    for idx, part in enumerate(parts):
        if idx % 2 == 1:
            # 仅处理 <style> 块内的遮罩选择器规则
            style_match = _STYLE_BLOCK_RE.fullmatch(part)
            if style_match:
                open_tag, css_body, close_tag = (
                    style_match.group(1),
                    style_match.group(2),
                    style_match.group(3),
                )

                def _update_css_rule(rule_match: re.Match[str]) -> str:
                    nonlocal total_bumped, total_seen_nonzero, found_scrim_target
                    selector, body = rule_match.group(1), rule_match.group(2)
                    if not _SCRIM_SELECTOR_RE.search(selector):
                        return rule_match.group(0)
                    new_body, bumped, seen = _bump_rgba_in_css(
                        body, step_alpha, max_alpha
                    )
                    if seen > 0:
                        found_scrim_target = True
                        total_seen_nonzero += seen
                        total_bumped += bumped
                    return f"{selector}{new_body}"

                new_css_body = _CSS_RULE_RE.sub(_update_css_rule, css_body)
                rebuilt_parts.append(f"{open_tag}{new_css_body}{close_tag}")
            else:
                rebuilt_parts.append(part)
            continue

        def _update_scrim_elem(elem_match: re.Match[str]) -> str:
            nonlocal total_bumped, total_seen_nonzero, found_scrim_target
            tag = elem_match.group("tag")
            attrs = elem_match.group("attrs")
            if not _SCRIM_CLASS_OR_ATTR_RE.search(attrs):
                return elem_match.group(0)
            style_m = _STYLE_ATTR_RE.search(attrs)
            if not style_m:
                return elem_match.group(0)
            style_val = style_m.group(3)
            new_style_val, bumped, seen = _bump_rgba_in_css(
                style_val, step_alpha, max_alpha
            )
            if seen > 0:
                found_scrim_target = True
                total_seen_nonzero += seen
                total_bumped += bumped
            if bumped == 0:
                return elem_match.group(0)
            new_attrs = (
                attrs[: style_m.start(3)] + new_style_val + attrs[style_m.end(3) :]
            )
            return f"<{tag}{new_attrs}>"

        rebuilt_parts.append(_SCRIM_ELEM_RE.sub(_update_scrim_elem, part))

    if found_scrim_target:
        if total_bumped > 0:
            return "".join(rebuilt_parts), {
                "status": "applied",
                "mode": "strengthen_existing",
                "bumped_count": total_bumped,
                "max_alpha": max_alpha,
            }
        return html_src, {
            "status": "skipped_manual",
            "reason": f"现有遮罩已达透明度上限 {max_alpha:.2f}，请调整文字颜色或背景图落字区",
        }

    # 情况 B：无现有遮罩但源码含 <img> 或 background-image
    if _BG_IMAGE_HINT_RE.search(html_src):
        is_dark = bool(_DARK_THEME_HINT_RE.search(html_src))
        r, g, b = (10, 14, 22) if is_dark else (247, 247, 245)
        scrim_div = (
            f'<div class="yf-auto-scrim" data-yf-auto-scrim="1" '
            f'style="position:absolute;inset:0;pointer-events:none;'
            f'background:linear-gradient(90deg, rgba({r},{g},{b},0.82) 0%, '
            f'rgba({r},{g},{b},0.62) 48%, rgba({r},{g},{b},0.26) 76%, '
            f'rgba({r},{g},{b},0.00) 100%);"></div>'
        )

        # 定位非保护区域内的插入点：优先首张全幅背景 <img>，其次顶层 <section>/<div ...slide...>
        protected_spans = [m.span() for m in _PROTECTED_BLOCK_RE.finditer(html_src)]

        def _is_outside_protected(pos: int) -> bool:
            for p_start, p_end in protected_spans:
                if p_start <= pos < p_end:
                    return False
            return True

        img_matches = [
            m for m in _IMG_TAG_RE.finditer(html_src) if _is_outside_protected(m.start())
        ]
        insert_pos: int | None = None
        if img_matches:
            preferred = [
                m for m in img_matches if _FULLBLEED_IMG_HINT_RE.search(m.group(0))
            ]
            target_img = preferred[0] if preferred else img_matches[0]
            insert_pos = target_img.end()
        else:
            container_matches = [
                m
                for m in _TOP_CONTAINER_RE.finditer(html_src)
                if _is_outside_protected(m.start())
            ]
            if container_matches:
                insert_pos = container_matches[0].end()
            else:
                body_match = _BODY_OPEN_RE.search(html_src)
                insert_pos = body_match.end() if body_match else 0

        new_html = html_src[:insert_pos] + "\n" + scrim_div + html_src[insert_pos:]
        return new_html, {
            "status": "applied",
            "mode": "inject_scrim",
            "rgb": [r, g, b],
            "polarity": "dark" if is_dark else "light",
        }

    # 情况 C：既无遮罩也无背景图
    return html_src, {
        "status": "skipped_manual",
        "reason": "页面既无现有遮罩也无背景图片，请人工核查文字与背景对比度",
    }


def _extract_element_inner_preview(html_src: str, tag: str, open_end: int) -> str:
    """提取起始标签后的纯文本预览，用于匹配 target_texts。"""
    close_re = re.compile(rf"</{re.escape(tag)}\s*>", re.IGNORECASE)
    close_match = close_re.search(html_src, open_end)
    snippet = html_src[open_end : close_match.start()] if close_match else html_src[open_end : open_end + 300]
    return re.sub(r"\s+", " ", _ANY_TAG_RE.sub("", snippet)).strip()


def repair_layout_overflow_html(
    html_src: str,
    *,
    scale: float = 0.92,
    target_texts: list[str] | None = None,
) -> tuple[str, list[dict[str, Any]]]:
    """对带内联 font-size 的文本容器做带底线的保守微缩放，并写入 data-yf-tuned 幂等标记。"""
    protected_spans = [m.span() for m in _PROTECTED_BLOCK_RE.finditer(html_src)]

    def _in_protected(start: int, end: int) -> bool:
        for p_start, p_end in protected_spans:
            if start < p_end and end > p_start:
                return True
        return False

    normalized_targets = [
        re.sub(r"\s+", "", t) for t in (target_texts or []) if isinstance(t, str) and t.strip()
    ]

    all_matches: list[re.Match[str]] = []
    for match in _INLINE_FONT_TAG_RE.finditer(html_src):
        if _in_protected(match.start(), match.end()):
            continue
        if _TUNED_ATTR_RE.search(match.group("attrs")):
            continue
        all_matches.append(match)

    if not all_matches:
        return html_src, []

    if normalized_targets:
        matched_subset: list[re.Match[str]] = []
        for match in all_matches:
            preview = _extract_element_inner_preview(
                html_src, match.group("tag"), match.end()
            )
            preview_norm = re.sub(r"\s+", "", preview)
            if preview_norm and any(
                t in preview_norm or preview_norm in t for t in normalized_targets
            ):
                matched_subset.append(match)
        chosen_matches = matched_subset if matched_subset else all_matches
    else:
        chosen_matches = all_matches

    changes: list[dict[str, Any]] = []
    out_chunks: list[str] = []
    cursor = 0

    for match in chosen_matches:
        tag_name = match.group("tag")
        attrs = match.group("attrs")
        style_m = _STYLE_ATTR_RE.search(attrs)
        if not style_m:
            continue

        style_val = style_m.group(3)
        fs_m = _FONT_SIZE_PX_RE.search(style_val)
        if not fs_m:
            continue

        try:
            orig_px = float(fs_m.group(2))
        except ValueError:
            continue

        is_title = (
            tag_name.lower() in ("h1", "h2")
            or bool(_TITLE_CLASS_RE.search(attrs))
            or orig_px >= 56.0
        )
        floor_px = MIN_TITLE_FONT_PX if is_title else MIN_BODY_FONT_PX

        # 严禁将字号缩到安全底线以下，也不反向放大已小于底线的字号
        if orig_px > floor_px:
            new_px = max(floor_px, round(orig_px * scale, 1))
        else:
            new_px = orig_px

        new_style_val = style_val
        font_changed = new_px < orig_px
        if font_changed:
            px_str = f"{int(new_px)}" if float(new_px).is_integer() else f"{new_px:.1f}"
            new_style_val = (
                style_val[: fs_m.start(2)] + px_str + style_val[fs_m.end(2) :]
            )

        orig_lh: float | None = None
        new_lh: float | None = None
        lh_changed = False
        lh_m = _UNITLESS_LINE_HEIGHT_RE.search(new_style_val)
        if lh_m:
            try:
                lh_val = float(lh_m.group(2))
                orig_lh = lh_val
                if lh_val > 1.35:
                    tightened = max(1.22, round(lh_val - 0.08, 2))
                    if tightened < lh_val:
                        new_lh = tightened
                        lh_changed = True
                        new_style_val = (
                            new_style_val[: lh_m.start(2)]
                            + f"{tightened:.2f}"
                            + new_style_val[lh_m.end(2) :]
                        )
            except ValueError:
                pass

        if not font_changed and not lh_changed:
            continue

        updated_attrs = (
            attrs[: style_m.start(3)] + new_style_val + attrs[style_m.end(3) :]
        )
        # 在自闭合斜杠前或属性末尾追加 data-yf-tuned="1"
        stripped_end = updated_attrs.rstrip()
        if stripped_end.endswith("/"):
            updated_attrs = stripped_end[:-1].rstrip() + ' data-yf-tuned="1" /'
        else:
            updated_attrs = stripped_end + ' data-yf-tuned="1"'

        new_tag = f"<{tag_name}{updated_attrs}>"
        out_chunks.append(html_src[cursor : match.start()])
        out_chunks.append(new_tag)
        cursor = match.end()

        changes.append(
            {
                "tag": tag_name.lower(),
                "orig_font_px": orig_px,
                "new_font_px": new_px,
                "floor_px": floor_px,
                "is_title": is_title,
                "orig_line_height": orig_lh,
                "new_line_height": new_lh,
            }
        )

    if not changes:
        return html_src, []

    out_chunks.append(html_src[cursor:])
    return "".join(out_chunks), changes


def _resolve_slide_map(deck_path: Path) -> dict[int, Path]:
    """解析 yf-deck.json 中的页面映射，所有路径均通过目录穿越校验。"""
    slide_map: dict[int, Path] = {}
    manifest = _read_json_safe(deck_path / "yf-deck.json")

    raw_slides = manifest.get("slides") or manifest.get("pages")
    if isinstance(raw_slides, list):
        for idx, entry in enumerate(raw_slides, start=1):
            page_num = idx
            rel_path: str | None = None
            if isinstance(entry, str):
                rel_path = entry
            elif isinstance(entry, dict):
                page_num = (
                    _parse_page_int(entry.get("page"))
                    or _parse_page_int(entry.get("slide"))
                    or _parse_page_int(entry.get("index"))
                    or idx
                )
                for key in ("file", "path", "html", "src", "href"):
                    val = entry.get(key)
                    if isinstance(val, str) and val.strip():
                        rel_path = val.strip()
                        break
            if rel_path:
                slide_map[page_num] = _safe_resolve_under(deck_path, rel_path)

    return slide_map


def _find_slide_file(deck_path: Path, page: int, slide_map: dict[int, Path]) -> Path | None:
    """优先从 yf-deck.json 映射定位页面 HTML，其次兼容默认 web/slides/sNN.html 路径。"""
    if page in slide_map and slide_map[page].is_file():
        return slide_map[page]

    candidates = (
        f"web/slides/s{page:02d}.html",
        f"web/slides/s{page}.html",
        f"slides/s{page:02d}.html",
        f"s{page:02d}.html",
        f"slides/slide-{page:02d}.html",
        f"slide-{page:02d}.html",
        f"slides/s{page}.html",
        f"s{page}.html",
    )
    for rel in candidates:
        resolved = _safe_resolve_under(deck_path, rel)
        if resolved.is_file():
            return resolved
    return None


def _compute_pixel_fail_signature(page: int, item: dict[str, Any]) -> str:
    """为同一份视觉审计的 pixel_fail 项生成确定性短签名，确保二次运行幂等。"""
    payload = json.dumps(
        {"page": page, "item": item},
        ensure_ascii=False,
        sort_keys=True,
        separators=(",", ":"),
    )
    return hashlib.sha1(payload.encode("utf-8")).hexdigest()[:12]


def _stamp_pixel_fail_marker(html_src: str, sig: str) -> str:
    """写入或更新 pixel_fail 审计签名注释标记，避免重复递增遮罩。"""
    marker = f"<!-- yf-auto-repair:pixel_fail:{sig} -->"
    if _PIXEL_FAIL_MARKER_RE.search(html_src):
        return _PIXEL_FAIL_MARKER_RE.sub("\n" + marker, html_src, count=1)
    if html_src.endswith("\n"):
        return html_src + marker + "\n"
    return html_src + "\n" + marker + "\n"


def _atomic_write_utf8_lf(target_path: Path, content: str) -> None:
    """使用临时文件 + os.replace 原子写入 UTF-8 LF 文本。"""
    normalized = content.replace("\r\n", "\n").replace("\r", "\n")
    tmp_path: Path | None = None
    try:
        with tempfile.NamedTemporaryFile(
            mode="w",
            encoding="utf-8",
            newline="\n",
            dir=str(target_path.parent),
            prefix=".yf_auto_repair_",
            suffix=".tmp",
            delete=False,
        ) as tmp_file:
            tmp_path = Path(tmp_file.name)
            tmp_file.write(normalized)
            tmp_file.flush()
            os.fsync(tmp_file.fileno())
        os.replace(tmp_path, target_path)
    except Exception:
        if tmp_path is not None and tmp_path.exists():
            try:
                tmp_path.unlink()
            except OSError:
                pass
        raise


_UNAUTH_FONT_RE = re.compile(r"未授权字体\s*'([^']+)'")
_OFF_BRAND_COLOR_RE = re.compile(r"非品牌色\s*(#[0-9A-Fa-f]{6})")
_SUGGEST_COLOR_RE = re.compile(r"品牌色\s*(#[0-9A-Fa-f]{6})")
_BRAND_STYLE_ATTR_RE = re.compile(r'(<[^>]*?\bstyle\s*=\s*)(["\'])(.*?)(\2)', re.IGNORECASE | re.DOTALL)
_BRAND_STYLE_BLOCK_RE = re.compile(r"(<style\b[^>]*>)(.*?)(</style>)", re.IGNORECASE | re.DOTALL)
_BRAND_FONT_SIZE_PX_RE = re.compile(r"(font-size\s*:\s*)(\d+(?:\.\d+)?)px\b", re.IGNORECASE)
_BRAND_TOP_PX_RE = re.compile(r"\btop\s*:\s*(\d+(?:\.\d+)?)px\b", re.IGNORECASE)


def _rewrite_css_brand_fragment(
    css_text: str,
    *,
    preferred_font: str | None = None,
    unauthorized_fonts: set[str] | None = None,
    color_replacements: dict[str, str] | None = None,
    min_body_px: float | None = None,
    skip_font_size: bool = False,
) -> tuple[str, dict[str, int]]:
    """仅对 CSS 声明片段执行幂等品牌合规收敛（字体、色值、正文字号下限）。"""
    out = css_text
    stats = {"font": 0, "color": 0, "font_size": 0}

    if preferred_font and unauthorized_fonts:
        for bad_font in sorted(unauthorized_fonts, key=len, reverse=True):
            if not bad_font or bad_font.lower() == preferred_font.lower():
                continue
            pat = re.compile(
                rf"(?<![A-Za-z0-9_-]){re.escape(bad_font)}(?![A-Za-z0-9_-])",
                re.IGNORECASE,
            )
            new_out, n_rep = pat.subn(preferred_font, out)
            if n_rep > 0:
                out = new_out
                stats["font"] += n_rep
                # 若首选授权字体非等宽体，同时清理遗留的 monospace 通用回退防止 Windows 映射回 Consolas
                if "mono" not in preferred_font.lower() and "consolas" not in preferred_font.lower():
                    out = re.sub(r",\s*monospace\b", ", sans-serif", out, flags=re.IGNORECASE)

    if color_replacements:
        for bad_hex, good_hex in color_replacements.items():
            if not bad_hex or not good_hex or bad_hex.upper() == good_hex.upper():
                continue
            pat = re.compile(re.escape(bad_hex), re.IGNORECASE)
            new_out, n_rep = pat.subn(good_hex, out)
            if n_rep > 0:
                out = new_out
                stats["color"] += n_rep

    if min_body_px is not None and not skip_font_size:
        m_top = _BRAND_TOP_PX_RE.search(out)
        top_val = float(m_top.group(1)) if m_top else None
        # 跳过顶/底页眉页脚辅助导航区（y <= 150px 或 y >= 960px）
        is_chrome = top_val is not None and (top_val <= 150.0 or top_val >= 960.0)
        if not is_chrome:
            def _bump_fs(m: re.Match[str]) -> str:
                val = float(m.group(2))
                if val + 0.05 < min_body_px:
                    stats["font_size"] += 1
                    target_i = int(round(min_body_px))
                    return f"{m.group(1)}{target_i}px"
                return m.group(0)

            out = _BRAND_FONT_SIZE_PX_RE.sub(_bump_fs, out)

    return out, stats


def repair_brand_compliance_html(
    html_src: str,
    *,
    preferred_font: str | None = None,
    unauthorized_fonts: set[str] | list[str] | None = None,
    color_replacements: dict[str, str] | None = None,
    min_body_px: float | None = None,
) -> tuple[str, dict[str, int]]:
    """安全白名单收敛单页 HTML 中的品牌违规（仅修改 <style> 块与 style 属性，绝不改正文或 <script>）。"""
    u_fonts = {str(f).strip() for f in (unauthorized_fonts or ()) if str(f).strip()}
    c_map = {str(k).strip().upper(): str(v).strip().upper() for k, v in (color_replacements or {}).items() if k and v}
    total_stats = {"font": 0, "color": 0, "font_size": 0}

    def _sub_style_attr(m: re.Match[str]) -> str:
        prefix, quote, css_body, end_q = m.group(1), m.group(2), m.group(3), m.group(4)
        low_tag = prefix.lower()
        skip_fs = any(tok in low_tag for tok in ("footer", "eyebrow", "rail", "page-num"))
        new_css, st = _rewrite_css_brand_fragment(
            css_body,
            preferred_font=preferred_font,
            unauthorized_fonts=u_fonts,
            color_replacements=c_map,
            min_body_px=min_body_px,
            skip_font_size=skip_fs,
        )
        for k in total_stats:
            total_stats[k] += st[k]
        return f"{prefix}{quote}{new_css}{end_q}"

    def _sub_style_block(m: re.Match[str]) -> str:
        open_t, css_body, close_t = m.group(1), m.group(2), m.group(3)
        new_css, st = _rewrite_css_brand_fragment(
            css_body,
            preferred_font=preferred_font,
            unauthorized_fonts=u_fonts,
            color_replacements=c_map,
            min_body_px=None,
            skip_font_size=True,
        )
        for k in total_stats:
            total_stats[k] += st[k]
        return f"{open_t}{new_css}{close_t}"

    updated = _BRAND_STYLE_ATTR_RE.sub(_sub_style_attr, html_src)
    updated = _BRAND_STYLE_BLOCK_RE.sub(_sub_style_block, updated)
    return updated, total_stats


def _load_brand_repair_plan(
    deck_path: Path,
    brand_audit_path: Path | str | None,
    brand_spec_path: Path | str | None,
) -> dict[str, Any]:
    """解析 brand-audit.json 与 brand-spec.json，提取逐页可执行品牌收敛任务与人工跳过项。"""
    plan: dict[str, Any] = {
        "preferred_font": None,
        "min_body_px": 28.0,
        "fonts_by_page": {},
        "colors_by_page": {},
        "min_fs_pages": set(),
        "manual_items": [],
    }
    if not brand_audit_path:
        return plan

    audit_file = Path(brand_audit_path)
    if not audit_file.is_absolute():
        audit_file = (deck_path / audit_file).resolve()
    audit_data = _read_json_safe(audit_file)
    if not audit_data:
        return plan

    if brand_spec_path:
        spec_file = Path(brand_spec_path)
        if not spec_file.is_absolute():
            spec_file = (deck_path / spec_file).resolve()
        spec_data = _read_json_safe(spec_file)
        allowed = [str(f).strip() for f in (spec_data.get("allowed_fonts") or ()) if str(f).strip()]
        if allowed:
            plan["preferred_font"] = allowed[0]
        if isinstance(spec_data.get("min_body_pt"), (int, float)):
            plan["min_body_px"] = max(28.0, float(spec_data["min_body_pt"]) * 2.0)

    for v in audit_data.get("violations") or ():
        if not isinstance(v, dict):
            continue
        page = _parse_page_int(v.get("slide"))
        if page is None:
            continue
        rule = str(v.get("rule") or "").strip().lower()
        detail = str(v.get("detail") or "")
        suggestion = str(v.get("suggestion") or "")
        if rule == "unauthorized_font":
            m_f = _UNAUTH_FONT_RE.search(detail)
            if m_f:
                plan["fonts_by_page"].setdefault(page, set()).add(m_f.group(1).strip())
            if not plan["preferred_font"]:
                m_sug = re.search(r"授权字族\s+([^。]+)", suggestion)
                if m_sug:
                    plan["preferred_font"] = m_sug.group(1).strip()
        elif rule == "off_brand_color":
            m_bad = _OFF_BRAND_COLOR_RE.search(detail)
            m_good = _SUGGEST_COLOR_RE.search(suggestion)
            if m_bad and m_good:
                plan["colors_by_page"].setdefault(page, {})[m_bad.group(1).upper()] = m_good.group(1).upper()
        elif rule == "font_size_below_min":
            plan["min_fs_pages"].add(page)
        elif rule in ("logo_zone_intrusion", "safe_margin_overflow"):
            plan["manual_items"].append({
                "page": page,
                "rule": f"brand:{rule}",
                "reason": detail or "品牌版心/LOGO 禁区侵占需人工调整版面",
            })

    if not plan["preferred_font"] and plan["fonts_by_page"]:
        plan["preferred_font"] = "Noto Sans SC"
    return plan


def repair_deck(
    deck_dir: Path | str,
    *,
    report_path: Path | str | None = None,
    visual_audit_path: Path | str | None = None,
    brand_audit_path: Path | str | None = None,
    brand_spec_path: Path | str | None = None,
    dry_run: bool = False,
    allow_layout_tune: bool = False,
    pages: set[int] | list[int] | None = None,
) -> dict[str, Any]:
    """根据诊断报告、视觉审计与品牌合规审计结果，对整套演示文稿执行安全白名单微修。"""
    deck_path = Path(deck_dir).resolve()
    inputs = load_repair_inputs(
        deck_path,
        report_path=report_path,
        visual_audit_path=visual_audit_path,
    )
    brand_plan = _load_brand_repair_plan(deck_path, brand_audit_path, brand_spec_path)
    slide_map = _resolve_slide_map(deck_path)
    allowed_pages: set[int] | None = (
        {int(p) for p in pages} if pages is not None else None
    )

    # 按页聚合各类修复任务
    num_unit_pages: set[int] = set()
    widow_samples_by_page: dict[int, list[str]] = {}
    pixel_fail_by_page: dict[int, dict[str, Any]] = {}
    layout_texts_by_page: dict[int, list[str]] = {}
    layout_pages: set[int] = set()

    for issue in inputs["typography_issues"]:
        page = _parse_page_int(issue.get("page"))
        if page is None:
            continue
        code = str(issue.get("code", "")).strip().lower()
        if code in ("num-unit-split", "num_unit_split"):
            num_unit_pages.add(page)
        elif code in ("cjk-widow", "cjk_widow"):
            sample = str(issue.get("sample", "") or "")
            widow_samples_by_page.setdefault(page, []).append(sample)

    for item in inputs["pixel_fail_items"]:
        page = _parse_page_int(item.get("page"))
        if page is not None and page not in pixel_fail_by_page:
            pixel_fail_by_page[page] = item

    for overlap in inputs["layout_overlaps"]:
        page = _parse_page_int(overlap.get("page"))
        if page is None:
            continue
        layout_pages.add(page)
        for text_key in ("sample", "text", "excerpt", "element_text"):
            val = overlap.get(text_key)
            if isinstance(val, str) and val.strip():
                layout_texts_by_page.setdefault(page, []).append(val.strip())

    for page in inputs["overflow_pages"]:
        layout_pages.add(page)

    brand_pages = (
        set(brand_plan["fonts_by_page"].keys())
        | set(brand_plan["colors_by_page"].keys())
        | set(brand_plan["min_fs_pages"])
    )
    candidate_pages = sorted(
        num_unit_pages
        | set(widow_samples_by_page.keys())
        | set(pixel_fail_by_page.keys())
        | layout_pages
        | brand_pages
    )
    if allowed_pages is not None:
        candidate_pages = [p for p in candidate_pages if p in allowed_pages]

    summary: dict[str, int] = {
        "num-unit-split": 0,
        "cjk-widow": 0,
        "pixel_fail": 0,
        "layout-tune": 0,
        "brand-compliance": 0,
    }
    actions: list[dict[str, Any]] = []
    skipped_manual: list[dict[str, Any]] = []
    for item in brand_plan["manual_items"]:
        if allowed_pages is None or item["page"] in allowed_pages:
            skipped_manual.append(item)
    repaired_pages_set: set[int] = set()
    modified_files: list[str] = []
    pending_writes: list[tuple[Path, str, str]] = []
    applied_count = 0

    for page in candidate_pages:
        slide_file = _find_slide_file(deck_path, page, slide_map)
        if slide_file is None:
            skipped_manual.append(
                {
                    "page": page,
                    "rule": "locate-slide",
                    "reason": f"未找到第 {page} 页对应的 HTML 文件",
                }
            )
            continue

        raw_html = slide_file.read_text(encoding="utf-8")
        original_lf = raw_html.replace("\r\n", "\n").replace("\r", "\n")
        current_html = original_lf
        rel_file = slide_file.relative_to(deck_path).as_posix()

        # 1. 数字与单位拆行修复
        if page in num_unit_pages:
            new_html, changes_cnt = repair_num_unit_split_html(current_html)
            if changes_cnt > 0 and new_html != current_html:
                current_html = new_html
                summary["num-unit-split"] += 1
                applied_count += 1
                repaired_pages_set.add(page)
                actions.append(
                    {
                        "page": page,
                        "file": rel_file,
                        "rule": "num-unit-split",
                        "status": "applied",
                        "changes_count": changes_cnt,
                    }
                )

        # 2. 中文标题孤字修复
        if page in widow_samples_by_page:
            for sample in widow_samples_by_page[page]:
                new_html, info = repair_cjk_widow_html(current_html, sample=sample)
                status = info.get("status")
                if status == "applied" and new_html != current_html:
                    current_html = new_html
                    summary["cjk-widow"] += 1
                    applied_count += 1
                    repaired_pages_set.add(page)
                    actions.append(
                        {
                            "page": page,
                            "file": rel_file,
                            "rule": "cjk-widow",
                            "status": "applied",
                            "before": info.get("before", ""),
                            "after": info.get("after", ""),
                        }
                    )
                elif status == "skipped_manual":
                    skipped_manual.append(
                        {
                            "page": page,
                            "file": rel_file,
                            "rule": "cjk-widow",
                            "sample": sample,
                            "reason": info.get("reason", "需人工调整标题断行"),
                        }
                    )

        # 3. 压图对比度加固（基于审计签名确保重复运行幂等）
        if page in pixel_fail_by_page:
            pf_item = pixel_fail_by_page[page]
            sig = _compute_pixel_fail_signature(page, pf_item)
            existing_marker = _PIXEL_FAIL_MARKER_RE.search(current_html)
            if not (existing_marker and existing_marker.group(1) == sig):
                new_html, info = repair_pixel_contrast_html(current_html)
                status = info.get("status")
                if status == "applied" and new_html != current_html:
                    current_html = _stamp_pixel_fail_marker(new_html, sig)
                    summary["pixel_fail"] += 1
                    applied_count += 1
                    repaired_pages_set.add(page)
                    actions.append(
                        {
                            "page": page,
                            "file": rel_file,
                            "rule": "pixel_fail",
                            "status": "applied",
                            "detail": info,
                        }
                    )
                elif status == "skipped_manual":
                    skipped_manual.append(
                        {
                            "page": page,
                            "file": rel_file,
                            "rule": "pixel_fail",
                            "reason": info.get("reason", "需人工调整对比度"),
                        }
                    )

        # 4. 排版溢出/重叠字号微调（仅在 allow_layout_tune=True 时生效）
        if page in layout_pages:
            if allow_layout_tune:
                new_html, tune_changes = repair_layout_overflow_html(
                    current_html,
                    target_texts=layout_texts_by_page.get(page) or None,
                )
                if tune_changes and new_html != current_html:
                    current_html = new_html
                    summary["layout-tune"] += 1
                    applied_count += 1
                    repaired_pages_set.add(page)
                    actions.append(
                        {
                            "page": page,
                            "file": rel_file,
                            "rule": "layout-tune",
                            "status": "applied",
                            "changes": tune_changes,
                        }
                    )
            else:
                skipped_manual.append(
                    {
                        "page": page,
                        "file": rel_file,
                        "rule": "layout-tune",
                        "reason": "检测到排版溢出或重叠，未启用 --allow-layout-tune，已跳过自动字号微调",
                    }
                )

        # 5. 企业品牌合规自动收敛（字体/品牌色/正文字号下限）
        if page in brand_pages:
            new_html, b_stats = repair_brand_compliance_html(
                current_html,
                preferred_font=brand_plan["preferred_font"],
                unauthorized_fonts=brand_plan["fonts_by_page"].get(page),
                color_replacements=brand_plan["colors_by_page"].get(page),
                min_body_px=brand_plan["min_body_px"] if page in brand_plan["min_fs_pages"] else None,
            )
            if sum(b_stats.values()) > 0 and new_html != current_html:
                current_html = new_html
                summary["brand-compliance"] += 1
                applied_count += 1
                repaired_pages_set.add(page)
                actions.append(
                    {
                        "page": page,
                        "file": rel_file,
                        "rule": "brand-compliance",
                        "status": "applied",
                        "stats": b_stats,
                    }
                )

        # 先在内存中暂存变更，全部页校验完成后再统一原子写盘
        if current_html != original_lf:
            pending_writes.append((slide_file, current_html, rel_file))

    if not dry_run:
        for slide_file, new_content, rel_file in pending_writes:
            _atomic_write_utf8_lf(slide_file, new_content)
            modified_files.append(rel_file)
    else:
        modified_files = [rel_file for _, _, rel_file in pending_writes]

    sorted_pages = sorted(repaired_pages_set)
    return {
        "ok": True,
        "schema": SCHEMA_VERSION,
        "dry_run": bool(dry_run),
        "deck_dir": str(deck_path),
        "repaired_slides": sorted_pages,
        "only_slides_arg": ",".join(map(str, sorted_pages)),
        "modified_files": modified_files,
        "applied_count": applied_count,
        "skipped_manual_count": len(skipped_manual),
        "actions": actions,
        "skipped_manual": skipped_manual,
        "summary": summary,
    }


def _parse_pages_arg(raw: str | None) -> set[int] | None:
    """解析 --pages 参数（支持逗号列表与起止区间，如 '2,3' 或 '2-4,6'）。"""
    if raw is None or not raw.strip():
        return None
    result: set[int] = set()
    for token in raw.split(","):
        part = token.strip()
        if not part:
            continue
        if "-" in part:
            bounds = part.split("-", 1)
            if bounds[0].strip().isdigit() and bounds[1].strip().isdigit():
                start, end = int(bounds[0].strip()), int(bounds[1].strip())
                if start >= 1 and end >= start:
                    result.update(range(start, end + 1))
                    continue
            raise ValueError(f"无效的页码区间: {part}")
        if part.isdigit() and int(part) >= 1:
            result.add(int(part))
        else:
            raise ValueError(f"无效的页码: {part}")
    return result


def _build_arg_parser() -> argparse.ArgumentParser:
    """构建命令行参数解析器。"""
    parser = argparse.ArgumentParser(
        prog="auto_repair.py",
        description="yf-ppt v4.5.0 确定性诊断报告 → 安全白名单 HTML 微修引擎",
    )
    parser.add_argument("deck_dir", help="演示文稿工程根目录路径")
    parser.add_argument(
        "--report",
        default=None,
        help="诊断报告 JSON 路径（默认 <deck_dir>/dist/deck.first-draft.json）",
    )
    parser.add_argument(
        "--visual-audit-json",
        default=None,
        help="视觉审计 JSON 路径（默认 <deck_dir>/dist/visual-audit/visual-audit.json）",
    )
    parser.add_argument(
        "--brand-audit-json",
        default=None,
        help="可选：品牌合规审计 JSON 路径（brand_audit.py 输出），启用字体/品牌色/字号自动收敛",
    )
    parser.add_argument(
        "--brand-spec",
        default=None,
        help="可选：企业品牌规范 JSON 路径（配合 --brand-audit-json 确定首选授权字体与字号红线）",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="仅演练统计修复动作，不写入磁盘",
    )
    parser.add_argument(
        "--allow-layout-tune",
        action="store_true",
        help="允许对溢出/重叠页执行带底线的内联字号与行高微调",
    )
    parser.add_argument(
        "--pages",
        default=None,
        help="仅处理指定页码（如 '2,3' 或 '2-4,6'）",
    )
    parser.add_argument(
        "--compact",
        action="store_true",
        help="输出单行紧凑 JSON",
    )
    parser.add_argument(
        "--json",
        action="store_true",
        help="以结构化 JSON 格式输出结果",
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    """CLI 主入口。"""
    if hasattr(sys.stdout, "reconfigure"):
        try:
            sys.stdout.reconfigure(encoding="utf-8")
        except Exception:
            pass

    parser = _build_arg_parser()
    args = parser.parse_args(argv)
    want_json = bool(args.json or args.compact)

    try:
        page_filter = _parse_pages_arg(args.pages)
        result = repair_deck(
            args.deck_dir,
            report_path=args.report,
            visual_audit_path=args.visual_audit_json,
            brand_audit_path=args.brand_audit_json,
            brand_spec_path=args.brand_spec,
            dry_run=args.dry_run,
            allow_layout_tune=args.allow_layout_tune,
            pages=page_filter,
        )
    except Exception as exc:
        err_payload = {
            "ok": False,
            "schema": SCHEMA_VERSION,
            "error": str(exc),
        }
        if want_json:
            print(json.dumps(err_payload, ensure_ascii=False))
        else:
            print(f"[auto_repair] 执行失败: {exc}", file=sys.stderr)
        return 1

    if want_json:
        if args.compact:
            print(json.dumps(result, ensure_ascii=False, separators=(",", ":")))
        else:
            print(json.dumps(result, ensure_ascii=False, indent=2))
    else:
        mode_label = "演练模式 (dry-run)" if result["dry_run"] else "已写盘"
        slides_label = result["only_slides_arg"] or "无"
        print(
            f"[auto_repair] {mode_label} | 应用修复: {result['applied_count']} | "
            f"人工跳过: {result['skipped_manual_count']} | 涉及页码: {slides_label}"
        )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

