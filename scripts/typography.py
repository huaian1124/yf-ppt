"""W3C clreq 中文光学微排版引擎（纯 Python 标准库，兼容 python -S）。

提供：
1. 中文孤字/寡行、数字与单位撕裂、行首避头标点与中英紧贴的非阻断审计；
2. 面向 PPTX（Unicode 不换行保护）与 HTML（状态机安全包裹）的光学断行保护；
3. 面向 OOXML `<a:rPr spc>` 与 `<a:spcPct>` 的 Display 负字距与光学行距计算。
"""
from __future__ import annotations

import math
import re
from typing import Any

# W3C clreq 行首禁排（避头）标点集合（含中文闭引号）
LINE_START_FORBIDDEN_PUNCT: frozenset[str] = frozenset(
    "、。，．；：？！）》」』】〉〕”’％‰℃…—·,.!?;:)]}%"
)

# O(N) 尾部标点剥离字符集（避免正则回溯 ReDoS）
_TRAILING_PUNCT_CHARS = "、。，．；：？！）》」』】〉〕…—·,.!?;:)]】\"'”’ \t\r\n"
_CJK_CHAR_RE = re.compile(r"[\u4e00-\u9fff]")
_LATIN_CHAR_RE = re.compile(r"[A-Za-z]")
_CJK_LATIN_STICKY_RE = re.compile(r"(?:[\u4e00-\u9fff][A-Za-z0-9]|[A-Za-z0-9][\u4e00-\u9fff])")

# 常见单位集合（ASCII 单位要求右边界，中文单位直接匹配）
_ASCII_UNITS = (
    "Tbps|Gbps|Mbps|kbps|fps|GHz|MHz|kHz|Hz|ms|min|px|pt|em|rem|TB|GB|MB|KB|km|cm|mm|mg|kg|s|h|B|m|g|%"
)
_CJK_UNITS = (
    "万元|亿元|小时|分钟|百分点|千瓦时|平方公里|平方米|"
    "年|月|日|天|时|分|秒|人|次|个|项|页|元|倍|名|位|席|条|类|套|支|家|篇|幅|种|组|份"
)

# 检出换行撕裂的数字+单位（例如 120\nfps、2026\n年、4.5\n%）
_NUM_UNIT_SPLIT_RE = re.compile(
    rf"(?P<num>\d+(?:\.\d+)?)[ \t]*\r?\n[ \t]*(?P<unit>(?:{_ASCII_UNITS})(?![A-Za-z0-9_])|(?:{_CJK_UNITS})|[‰℃°])"
)

# 匹配受保护的数字+单位/日期/比例/版本号片段（使用精确 ASCII 左边界，兼容紧邻汉字且不劈断小数或 IP）
_PROTECT_TOKEN_RE = re.compile(
    rf"(?<![A-Za-z0-9_.])(?:"
    rf"(?:v\d+(?:\.\d+){{1,2}}(?![A-Za-z0-9_.-]))"
    rf"|(?:\d+(?:\.\d+)?\s*[:∶]\s*\d+(?:\.\d+)?(?![A-Za-z0-9_.]))"
    rf"|(?:\d+(?:\.\d+)?[ \t]*(?:(?:{_ASCII_UNITS})(?![A-Za-z0-9_])|(?:{_CJK_UNITS})|[‰℃°]))"
    rf")"
)

_URL_RE = re.compile(r"(?:https?|ftp|file)://[^\s<>'\"]+", re.IGNORECASE)
_ENTITY_RE = re.compile(r"&(?:#\d+|#x[0-9a-fA-F]+|[A-Za-z][A-Za-z0-9]{1,31});")
_MAX_SCAN_CHARS = 20_000

# HTML 保护模式禁止注入 <span> 的原始文本与代码/矢量容器
_RAW_TEXT_TAGS: frozenset[str] = frozenset({"script", "style", "textarea", "title", "noscript"})
_SKIP_CONTAINER_TAGS: frozenset[str] = frozenset({"pre", "code", "kbd", "samp", "svg", "math", "option"})
_VOID_HTML_TAGS: frozenset[str] = frozenset({
    "area", "base", "br", "col", "embed", "hr", "img", "input", "link", "meta", "param", "source", "track", "wbr"
})
_CLASS_NOWRAP_RE = re.compile(
    r"""\bclass\s*=\s*(?:"[^"]*\byf-nowrap\b[^"]*"|'[^']*\byf-nowrap\b[^']*'|yf-nowrap(?=\s|/|$))""",
    re.IGNORECASE,
)


def _safe_int(value: Any, default: int) -> int:
    if isinstance(value, bool) or value is None:
        return default
    if isinstance(value, (int, float)):
        if isinstance(value, float) and not math.isfinite(value):
            return default
        return int(value)
    try:
        parsed = float(str(value).strip())
        return int(parsed) if math.isfinite(parsed) else default
    except (ValueError, TypeError):
        return default


def _cjk_count(text: str) -> int:
    return len(_CJK_CHAR_RE.findall(text))


def _is_cjk_dominant(text: str) -> bool:
    cjk = _cjk_count(text)
    latin = len(_LATIN_CHAR_RE.findall(text))
    if cjk == 0 and latin == 0:
        return True
    return cjk >= latin


def audit_cjk_typography(slides_text: list[dict[str, Any] | str] | None) -> dict[str, Any]:
    """对全稿标题与正文执行非阻断 W3C clreq 中文光学微排版体检。"""
    counts = {
        "cjk-widow": 0,
        "num-unit-split": 0,
        "clreq-line-start-punct": 0,
        "cjk-latin-sticky": 0,
    }
    issues: list[dict[str, Any]] = []
    if not isinstance(slides_text, list):
        return {"issues": issues, "counts": counts, "total": 0}

    for idx, entry in enumerate(slides_text, start=1):
        if isinstance(entry, str):
            page = idx
            title = ""
            texts = [entry]
            max_title_chars = None
        elif isinstance(entry, dict):
            page = _safe_int(entry.get("page"), idx)
            title = str(entry.get("title") or "")
            raw_texts = entry.get("texts")
            if isinstance(raw_texts, list):
                texts = [str(t) for t in raw_texts if t is not None]
            elif isinstance(raw_texts, str):
                texts = [raw_texts]
            else:
                texts = []
            mtc_int = _safe_int(entry.get("max_title_chars"), 0)
            max_title_chars = mtc_int if mtc_int >= 6 else None
        else:
            continue

        # 1. 标题孤字/寡行检测（使用 O(N) str.rstrip 防止 ReDoS）
        title_scan = title[:_MAX_SCAN_CHARS]
        if title_scan.strip():
            lines = [ln.strip() for ln in title_scan.splitlines() if ln.strip()]
            if len(lines) >= 2:
                prev_cjk = _cjk_count(lines[-2].rstrip(_TRAILING_PUNCT_CHARS))
                last_clean = lines[-1].rstrip(_TRAILING_PUNCT_CHARS)
                last_cjk = _cjk_count(last_clean)
                if prev_cjk >= 4 and 1 <= last_cjk <= 2 and len(last_clean) <= 3:
                    counts["cjk-widow"] += 1
                    issues.append({
                        "page": page,
                        "code": "cjk-widow",
                        "sample": f"{lines[-2][-6:]} / {lines[-1]}",
                        "message": f"第 {page} 页标题末行仅余「{lines[-1]}」，建议按语义短语提前换行防孤字。",
                    })
            elif max_title_chars is not None and len(lines) == 1:
                only = lines[0].rstrip(_TRAILING_PUNCT_CHARS)
                total_cjk = _cjk_count(only)
                rem = total_cjk % max_title_chars
                if total_cjk > max_title_chars and 1 <= rem <= 2:
                    counts["cjk-widow"] += 1
                    issues.append({
                        "page": page,
                        "code": "cjk-widow",
                        "sample": only[-6:],
                        "message": f"第 {page} 页标题按单行 {max_title_chars} 字折行时末行仅余 {rem} 字，建议微调语序或版宽。",
                    })

        # 2. 扫描标题与正文块（若 texts 已包含与 title 相同的首条记录则只扫一次，防翻倍计数）
        blocks: list[str] = []
        title_norm = title_scan.strip()
        if title_norm:
            blocks.append(title_scan)
        skipped_dup_title = False
        for t in texts:
            t_scan = t[:_MAX_SCAN_CHARS]
            if title_norm and not skipped_dup_title and t_scan.strip() == title_norm:
                skipped_dup_title = True
                continue
            blocks.append(t_scan)

        sticky_samples: list[str] = []
        sticky_page_hits = 0

        for block in blocks:
            if not block:
                continue
            for m in _NUM_UNIT_SPLIT_RE.finditer(block):
                counts["num-unit-split"] += 1
                sample = f"{m.group('num')}\\n{m.group('unit')}"
                issues.append({
                    "page": page,
                    "code": "num-unit-split",
                    "sample": sample,
                    "message": f"第 {page} 页出现数字与单位被换行拆断（{sample}），建议合并同行或加不换行保护。",
                })
            split_lines = block.splitlines()
            for ln in split_lines[1:]:
                stripped = ln.lstrip(" \t")
                if stripped and stripped[0] in LINE_START_FORBIDDEN_PUNCT:
                    counts["clreq-line-start-punct"] += 1
                    issues.append({
                        "page": page,
                        "code": "clreq-line-start-punct",
                        "sample": stripped[:8],
                        "message": f"第 {page} 页折行后行首出现避头标点「{stripped[0]}」，请核对断行位置。",
                    })
            for m_st in _CJK_LATIN_STICKY_RE.finditer(block):
                sticky_page_hits += 1
                if len(sticky_samples) < 3:
                    start = max(0, m_st.start() - 2)
                    end = min(len(block), m_st.end() + 2)
                    sticky_samples.append(block[start:end].replace("\n", " "))

        if sticky_page_hits > 0:
            counts["cjk-latin-sticky"] += sticky_page_hits
            issues.append({
                "page": page,
                "code": "cjk-latin-sticky",
                "count": sticky_page_hits,
                "sample": "、".join(sticky_samples),
                "message": f"第 {page} 页检测到 {sticky_page_hits} 处中英文/数字紧贴（如 {'、'.join(sticky_samples)}）。",
            })

    return {
        "issues": issues,
        "counts": counts,
        "total": len(issues),
    }


def _protect_plain_segment(segment: str, *, mode: str) -> str:
    """对纯文本片段施加数字+单位不换行保护，自动跳过 URL 与 HTML 实体。"""
    if not segment:
        return segment
    skip_spans: list[tuple[int, int]] = []
    for rx in (_URL_RE, _ENTITY_RE):
        for m in rx.finditer(segment):
            skip_spans.append((m.start(), m.end()))

    def _in_skip(start: int, end: int) -> bool:
        for s0, s1 in skip_spans:
            if start < s1 and end > s0:
                return True
        return False

    def _repl(match: re.Match[str]) -> str:
        s, e = match.start(), match.end()
        if _in_skip(s, e):
            return match.group(0)
        tok = match.group(0)
        if mode == "html":
            return f'<span class="yf-nowrap">{tok}</span>'
        if "\u2060" in tok or "\u00a0" in tok:
            return tok
        if re.search(r"[ \t]+", tok):
            return re.sub(r"[ \t]+", "\u00a0", tok)
        return re.sub(r"(\d)(?=[^\d.\s:])", "\\1\u2060", tok, count=1)

    return _PROTECT_TOKEN_RE.sub(_repl, segment)


def _apply_html_optical_breaks(html_text: str) -> str:
    """单趟状态机扫描 HTML：严格跳过注释、原始文本/代码/SVG 容器、标签属性与已有 yf-nowrap 区块，且保留正文裸 '<'。"""
    out: list[str] = []
    n = len(html_text)
    i = 0
    raw_end_tag: str | None = None
    # 元素栈记录 (tag_name, adds_skip_depth)，保证父标签闭合时自动回收未闭合子 span 的保护状态
    elem_stack: list[tuple[str, bool]] = []
    skip_depth = 0

    def _emit_text(chunk: str) -> None:
        if not chunk:
            return
        out.append(chunk if skip_depth > 0 else _protect_plain_segment(chunk, mode="html"))

    while i < n:
        if raw_end_tag is not None:
            close_pat = re.compile(rf"</{raw_end_tag}\s*>", re.IGNORECASE)
            m = close_pat.search(html_text, i)
            if m is None:
                out.append(html_text[i:])
                break
            out.append(html_text[i : m.end()])
            i = m.end()
            raw_end_tag = None
            continue

        lt = html_text.find("<", i)
        if lt == -1:
            _emit_text(html_text[i:])
            break

        # 仅当 '<' 后紧跟合法标签/注释/声明起始符时视作标签，否则把正文中的裸 '<'（如 '< 120 fps'）当作普通文本
        if lt + 1 >= n or not (html_text[lt + 1].isalpha() or html_text[lt + 1] in "/!?"):
            # 把 i..lt+1 作为纯文本连续扫描，向后寻找下一个真正的标签起始位置
            next_pos = lt + 1
            while next_pos < n:
                nxt = html_text.find("<", next_pos)
                if nxt == -1:
                    next_pos = n
                    break
                if nxt + 1 < n and (html_text[nxt + 1].isalpha() or html_text[nxt + 1] in "/!?"):
                    next_pos = nxt
                    break
                next_pos = nxt + 1
            _emit_text(html_text[i:next_pos])
            i = next_pos
            continue

        if lt > i:
            _emit_text(html_text[i:lt])

        # HTML 注释 <!-- ... -->（兼容简写 <!--> 与 <!--->）
        if html_text.startswith("<!--", lt):
            if html_text.startswith("<!-->", lt):
                out.append("<!-->")
                i = lt + 5
                continue
            if html_text.startswith("<!--->", lt):
                out.append("<!--->")
                i = lt + 6
                continue
            end_c = html_text.find("-->", lt + 4)
            if end_c == -1:
                out.append(html_text[lt:])
                break
            out.append(html_text[lt : end_c + 3])
            i = end_c + 3
            continue

        # 查找标签闭合 '>'，跳过引号内部
        j = lt + 1
        quote: str | None = None
        while j < n:
            ch = html_text[j]
            if quote is not None:
                if ch == quote:
                    quote = None
            elif ch in ("'", '"'):
                quote = ch
            elif ch == ">":
                break
            j += 1
        if j >= n:
            out.append(html_text[lt:])
            break

        tag_raw = html_text[lt : j + 1]
        out.append(tag_raw)
        i = j + 1

        inner = tag_raw[1:-1].strip()
        if not inner or inner.startswith(("!", "?")):
            continue
        is_closing = inner.startswith("/")
        is_self_closing = inner.endswith("/")
        name_m = re.match(r"^/?([A-Za-z][A-Za-z0-9:-]*)", inner)
        if not name_m:
            continue
        tag_name = name_m.group(1).lower()

        if not is_closing and not is_self_closing and tag_name in _RAW_TEXT_TAGS:
            raw_end_tag = tag_name
            continue

        if is_closing:
            # 向上匹配最近同名开启标签，自动释放中间未闭合子元素持有的 skip_depth
            for pos in range(len(elem_stack) - 1, -1, -1):
                if elem_stack[pos][0] == tag_name:
                    popped = elem_stack[pos:]
                    del elem_stack[pos:]
                    for _, added in popped:
                        if added and skip_depth > 0:
                            skip_depth -= 1
                    break
        elif not is_self_closing and tag_name not in _VOID_HTML_TAGS:
            adds_skip = (tag_name in _SKIP_CONTAINER_TAGS) or bool(_CLASS_NOWRAP_RE.search(inner))
            elem_stack.append((tag_name, adds_skip))
            if adds_skip:
                skip_depth += 1

    return "".join(out)


def apply_cjk_optical_breaks(text: str | None, *, mode: str = "pptx") -> str:
    """对文本或 HTML 片段施加数字/单位/日期/比例光学不换行保护（幂等、安全）。"""
    if not text:
        return ""
    raw = str(text)
    if mode not in ("pptx", "html"):
        raise ValueError(f"不支持的排版保护模式：{mode!r}（仅支持 'pptx' 或 'html'）")
    if mode == "html":
        return _apply_html_optical_breaks(raw)
    return _protect_plain_segment(raw, mode="pptx")


def compute_display_tracking_hundredths(font_pt: float, text: str = "") -> int:
    """计算 OOXML `<a:rPr spc="..."/>` 光学字距（单位：百分之一磅）。"""
    if isinstance(font_pt, bool) or not isinstance(font_pt, (int, float)) or not math.isfinite(float(font_pt)):
        return 0
    pt = float(font_pt)
    if pt <= 0:
        return 0
    s = str(text or "").strip()
    if pt >= 48.0:
        return -20 if _is_cjk_dominant(s) else -25
    if pt >= 32.0:
        return -10 if _is_cjk_dominant(s) else -15
    if pt <= 16.0 and s and _cjk_count(s) == 0:
        letters = _LATIN_CHAR_RE.findall(s)
        if len(letters) >= 2 and s == s.upper():
            return 40
    return 0


def compute_optical_line_spacing_pct(font_pt: float, *, is_cjk: bool = True) -> int:
    """计算 OOXML `<a:spcPct val="..."/>` 光学行距（千分比整数，如 122000 = 122%）。"""
    if isinstance(font_pt, bool) or not isinstance(font_pt, (int, float)) or not math.isfinite(float(font_pt)):
        return 138000 if is_cjk else 128000
    pt = float(font_pt)
    if pt >= 48.0:
        return 114000 if is_cjk else 108000
    if pt >= 28.0:
        return 122000 if is_cjk else 115000
    return 138000 if is_cjk else 128000
