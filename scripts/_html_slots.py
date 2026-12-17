"""共享纯标准库 HTML 槽位扫描与安全替换基座（兼容 `python -S` 与 Python 3.14）。

统一收口 chart_delivery / advanced_charts / native_diagrams / native_math_code / fill_template
共用的行首偏移计算、自闭合标签展开、页码追踪与区间拼接逻辑，彻底消除多份手写 HTMLParser 漂移。
"""
from __future__ import annotations

from html.parser import HTMLParser
import re
from typing import Any, Iterable

HTML_VOID_TAGS: frozenset[str] = frozenset({
    "area", "base", "br", "col", "embed", "hr", "img", "input",
    "link", "meta", "param", "source", "track", "wbr",
})


def build_line_starts(source: str) -> list[int]:
    """预计算每行起始字符偏移（1-based 行号对应 lines[line - 1]）。"""
    starts = [0]
    for line in source.splitlines(keepends=True):
        starts.append(starts[-1] + len(line))
    return starts


class BaseLineTrackingHTMLParser(HTMLParser):
    """兼容 Python 3.14 的源码偏移追踪 HTMLParser 基类（绝不覆写内部 `self.offset`）。"""

    def __init__(self, source: str):
        super().__init__(convert_charrefs=False)
        self.source = source
        self.line_starts = build_line_starts(source)

    def _source_pos(self) -> int:
        line, col = self.getpos()
        return self.line_starts[line - 1] + col


class AttrSlotScanner(BaseLineTrackingHTMLParser):
    """扫描带指定 `data-yf-*` 属性的容器槽位，记录页码、属性、起止偏移与是否自闭合。"""

    def __init__(self, source: str, tracked_attrs: Iterable[str]):
        super().__init__(source)
        self.tracked_attrs: tuple[str, ...] = tuple(tracked_attrs)
        self.count = 0
        self.stack: list[list[Any]] = []
        # 每条槽位：(page, attrs_dict, start_idx, end_idx, is_self_closing, tag_name)
        self.slots: list[tuple[int, dict[str, str | None], int, int, bool, str]] = []

    def _matches(self, info: dict[str, str | None]) -> bool:
        return any(attr in info for attr in self.tracked_attrs)

    def handle_startendtag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        info = dict(attrs)
        if self._matches(info):
            pos = self._source_pos()
            raw = self.get_starttag_text() or ""
            self.slots.append((self.count, info, pos, pos + len(raw), True, tag))

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        info = dict(attrs)
        classes = (info.get("class") or "").split()
        is_slide = bool(info.get("data-slide") or "slide" in classes)
        if is_slide:
            self.count += 1
        start = self._source_pos() + len(self.get_starttag_text() or "")
        tracked = self._matches(info)
        if tag in HTML_VOID_TAGS:
            return
        self.stack.append([tag, is_slide, (self.count, info, start, tag) if tracked else None])

    def handle_endtag(self, tag: str) -> None:
        for idx in range(len(self.stack) - 1, -1, -1):
            if self.stack[idx][0] == tag:
                item = self.stack[idx][2]
                del self.stack[idx:]
                if item:
                    self.slots.append((item[0], item[1], item[2], self._source_pos(), False, item[3]))
                return


def scan_attr_slots(source: str, tracked_attrs: Iterable[str]) -> tuple[list[tuple[int, dict[str, str | None], int, int, bool, str]], int]:
    """一次扫描并返回 `(按起始位置排序的槽位列表, 检测到的页数)`。"""
    parser = AttrSlotScanner(source, tracked_attrs)
    parser.feed(source)
    parser.close()
    return sorted(parser.slots, key=lambda s: s[2]), parser.count


def render_slot_replacement(
    source: str,
    left: int,
    right: int,
    is_self_closing: bool,
    tag: str,
    rendered_html: str,
) -> tuple[int, int, str] | None:
    """为单个空槽位或自闭合槽位生成替换三元组；已有手工内容时返回 None 不覆盖。"""
    if is_self_closing:
        open_tag = re.sub(r"\s*/\s*>$", ">", source[left:right])
        return (left, right, f"{open_tag}{rendered_html}</{tag}>")
    body = source[left:right]
    if not re.sub(r"<!--.*?-->", "", body, flags=re.S).strip():
        return (left, right, rendered_html)
    return None


def apply_replacements(source: str, changes: list[tuple[int, int, str]]) -> str:
    """按起始位置顺序非重叠拼接替换结果，保留源 HTML 其余字节原样。"""
    if not changes:
        return source
    chunks: list[str] = []
    cursor = 0
    for left, right, val in sorted(changes, key=lambda c: c[0]):
        chunks.extend((source[cursor:left], val))
        cursor = right
    chunks.append(source[cursor:])
    return "".join(chunks)
