#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""yf-ppt v4.3.0 离线网页 E 键改字真回写引擎（100% 纯 Python 标准库）。"""

from __future__ import annotations

import argparse
import html
import json
import os
import re
import sys
from pathlib import Path
from typing import Any

SCHEMA_VERSION = "yf-text-edits/v1"

# 将 HTML 切分为：注释 / style / script / 普通标签 / 普通文本节点
_HTML_TOKEN_RE = re.compile(
    r"(<!--.*?-->"
    r"|<style\b[^>]*>.*?</style>"
    r"|<script\b[^>]*>.*?</script>"
    r"|<[^>]+>)",
    re.IGNORECASE | re.DOTALL,
)

# 匹配 HTML 实体或单个字符（用于建立解码文本与原始源码偏移的精确映射）
_ENTITY_OR_CHAR_RE = re.compile(
    r"&(?:#\d+|#x[0-9a-fA-F]+|[a-zA-Z][a-zA-Z0-9]*);|.",
    re.DOTALL,
)


def _load_deck_manifest(deck_dir: Path) -> tuple[Path, dict[str, Any]]:
    """读取 yf-deck.json 清单文件。"""
    manifest_path = deck_dir / "yf-deck.json"
    if not manifest_path.is_file():
        raise FileNotFoundError(f"未找到清单文件: {manifest_path}")
    data = json.loads(manifest_path.read_text(encoding="utf-8-sig"))
    if not isinstance(data, dict) or not isinstance(data.get("slides"), list):
        raise ValueError(f"yf-deck.json 格式非法，缺少 slides 列表: {manifest_path}")
    return manifest_path, data


def _safe_resolve_under(base_dir: Path, rel_path: str | Path) -> Path:
    """解析路径并防止目录穿越。"""
    base_resolved = base_dir.resolve()
    target = (base_resolved / rel_path).resolve()
    if not target.is_relative_to(base_resolved):
        raise ValueError(f"检测到非法路径穿越: {rel_path}")
    return target


def resolve_slide_file(
    deck_dir: Path,
    *,
    slide_id: str | None = None,
    page: int | None = None,
) -> tuple[int, Path]:
    """定位幻灯片对应的 1-based 页码与 HTML 文件路径。"""
    deck_path = Path(deck_dir)
    _, manifest = _load_deck_manifest(deck_path)
    slides: list[dict[str, Any]] = manifest["slides"]

    matched_idx: int | None = None
    matched_row: dict[str, Any] | None = None

    # 优先按 slide_id 匹配，防止页序调整后串页
    if slide_id:
        for idx, row in enumerate(slides):
            if not isinstance(row, dict):
                continue
            if row.get("id") == slide_id or row.get("slide_id") == slide_id:
                matched_idx = idx
                matched_row = row
                break

    # 匹配不到时再按 1-based page 定位
    if matched_row is None and page is not None:
        if not isinstance(page, int) or page < 1 or page > len(slides):
            raise ValueError(f"页码超出范围: page={page}（总页数 {len(slides)}）")
        matched_idx = page - 1
        row = slides[matched_idx]
        if isinstance(row, dict):
            matched_row = row
        else:
            matched_row = {}

    if matched_idx is None or matched_row is None:
        raise ValueError(f"无法定位目标幻灯片: slide_id={slide_id!r}, page={page!r}")

    resolved_page = matched_idx + 1
    rel_file = matched_row.get("file") or f"web/slides/s{resolved_page:02d}.html"
    slide_path = _safe_resolve_under(deck_path, str(rel_file))
    return resolved_page, slide_path


def _normalize_ws(text: str) -> str:
    """折叠连续空白并去除首尾空白。"""
    return re.sub(r"\s+", " ", text).strip()


def _encode_updated_text(updated: str) -> str:
    """转义 HTML 特殊字符，并将换行符转换为 <br/>。"""
    normalized = updated.replace("\r\n", "\n").replace("\r", "\n")
    escaped = html.escape(normalized, quote=False)
    return escaped.replace("\n", "<br/>")


def _build_decoded_map(raw_segment: str) -> tuple[str, list[tuple[int, int]]]:
    """将原始文本片段解码并折叠空白，同时保留每个字符到原始片段偏移的映射。"""
    decoded_chars: list[str] = []
    spans: list[tuple[int, int]] = []
    prev_space = False

    for m in _ENTITY_OR_CHAR_RE.finditer(raw_segment):
        token = m.group(0)
        raw_start, raw_end = m.span()
        unescaped = html.unescape(token)
        for ch in unescaped:
            if ch.isspace():
                if not prev_space:
                    decoded_chars.append(" ")
                    spans.append((raw_start, raw_end))
                    prev_space = True
                else:
                    # 合并连续空白到上一个空格的结束偏移
                    prev_s, _ = spans[-1]
                    spans[-1] = (prev_s, raw_end)
            else:
                decoded_chars.append(ch)
                spans.append((raw_start, raw_end))
                prev_space = False

    return "".join(decoded_chars), spans


def replace_text_in_html_source(
    html_src: str,
    original: str,
    updated: str,
    *,
    strict_unique: bool = True,
) -> tuple[str, int]:
    """仅在 HTML 标签外的普通文本节点中执行精确替换。"""
    if not original:
        raise ValueError("original 文本不能为空")

    needle = _normalize_ws(html.unescape(original))
    if not needle:
        raise ValueError(f"original 文本折叠空白后为空: {original!r}")

    replacement_html = _encode_updated_text(updated)
    parts = _HTML_TOKEN_RE.split(html_src)
    matches: list[tuple[int, int, int]] = []  # (part_idx, raw_start, raw_end)

    for idx, part in enumerate(parts):
        # 奇数索引为正则捕获的 comment/style/script/tag，严禁修改
        if idx % 2 == 1 or not part:
            continue
        decoded, spans = _build_decoded_map(part)
        search_pos = 0
        while True:
            hit = decoded.find(needle, search_pos)
            if hit == -1:
                break
            end_pos = hit + len(needle)
            raw_start = spans[hit][0]
            raw_end = spans[end_pos - 1][1]
            matches.append((idx, raw_start, raw_end))
            search_pos = end_pos

    hit_count = len(matches)
    excerpt = original[:60].replace("\n", " ")
    if hit_count == 0:
        raise ValueError(f"在 HTML 文本节点中未找到目标文本: {excerpt!r}")
    if strict_unique and hit_count > 1:
        raise ValueError(
            f"目标文本命中 {hit_count} 处存在歧义，拒绝盲改（可传 --allow-multi 允许批量替换）: {excerpt!r}"
        )

    # 从后往前替换，避免偏移失效
    by_part: dict[int, list[tuple[int, int]]] = {}
    for part_idx, r_start, r_end in matches:
        by_part.setdefault(part_idx, []).append((r_start, r_end))

    for part_idx, ranges in by_part.items():
        seg = parts[part_idx]
        for r_start, r_end in sorted(ranges, key=lambda item: item[0], reverse=True):
            seg = seg[:r_start] + replacement_html + seg[r_end:]
        parts[part_idx] = seg

    return "".join(parts), hit_count


def _atomic_write_text(path: Path, content: str) -> None:
    """先写同目录临时文件再 os.replace，保证原子写盘与纯净 LF 行尾。"""
    tmp_path = path.with_name(f".{path.name}.tmp")
    normalized = content.replace("\r\n", "\n").replace("\r", "\n")
    try:
        with tmp_path.open("w", encoding="utf-8", newline="\n") as fh:
            fh.write(normalized)
        os.replace(tmp_path, path)
    except Exception:
        if tmp_path.exists():
            try:
                tmp_path.unlink()
            except OSError:
                pass
        raise


def _load_edits_payload(edits_source: Path | str | dict[str, Any]) -> dict[str, Any]:
    """加载 text-edits.json 数据载荷。"""
    if isinstance(edits_source, dict):
        payload = edits_source
    else:
        p = Path(edits_source)
        payload = json.loads(p.read_text(encoding="utf-8"))
    if not isinstance(payload, dict):
        raise ValueError("text-edits 载荷必须为 JSON 对象")
    schema = payload.get("schema")
    if schema is not None and schema != SCHEMA_VERSION:
        raise ValueError(f"不支持的 edits schema: {schema!r}（期望 {SCHEMA_VERSION!r}）")
    edits = payload.get("edits")
    if not isinstance(edits, list):
        raise ValueError("text-edits 载荷缺少 edits 列表")
    return payload


def apply_text_edits_to_deck(
    deck_dir: Path | str,
    edits_source: Path | str | dict[str, Any],
    *,
    dry_run: bool = False,
    strict_unique: bool = True,
) -> dict[str, Any]:
    """在内存中校验并应用全部文本修改，全部成功后再原子写盘。"""
    deck_path = Path(deck_dir).resolve()
    manifest_path, manifest = _load_deck_manifest(deck_path)
    payload = _load_edits_payload(edits_source)
    edits: list[dict[str, Any]] = payload["edits"]

    file_buffers: dict[Path, str] = {}
    dirty_files: set[Path] = set()
    manifest_dirty = False
    target_pages: set[int] = set()
    diffs: list[dict[str, Any]] = []
    applied_count = 0

    for entry in edits:
        if not isinstance(entry, dict):
            raise ValueError(f"edits 项必须为对象: {entry!r}")
        slide_id = entry.get("slide_id")
        page_raw = entry.get("page")
        page_num = int(page_raw) if (not isinstance(page_raw, bool) and isinstance(page_raw, (int, float))) else None
        original = entry.get("original")
        updated = entry.get("updated")

        if not isinstance(original, str) or not isinstance(updated, str):
            raise ValueError(f"edit 项缺少字符串 original/updated: {entry!r}")

        resolved_page, slide_path = resolve_slide_file(
            deck_path,
            slide_id=str(slide_id) if slide_id else None,
            page=page_num,
        )
        if not slide_path.is_file():
            raise FileNotFoundError(f"未找到幻灯片 HTML 文件: {slide_path}")

        if slide_path not in file_buffers:
            file_buffers[slide_path] = slide_path.read_text(encoding="utf-8")

        new_html, hit_count = replace_text_in_html_source(
            file_buffers[slide_path],
            original,
            updated,
            strict_unique=strict_unique,
        )
        file_buffers[slide_path] = new_html
        dirty_files.add(slide_path)
        target_pages.add(resolved_page)
        applied_count += hit_count

        # 若 yf-deck.json 中对应页的 title 与 original 完全一致，则自动同步更新
        row = manifest["slides"][resolved_page - 1]
        resolved_slide_id = ""
        if isinstance(row, dict):
            resolved_slide_id = str(row.get("id") or row.get("slide_id") or slide_id or "")
            if row.get("title") == original:
                row["title"] = updated
                manifest_dirty = True
        elif slide_id:
            resolved_slide_id = str(slide_id)

        rel_file = slide_path.relative_to(deck_path).as_posix()
        diffs.append(
            {
                "page": resolved_page,
                "slide_id": resolved_slide_id,
                "file": rel_file,
                "original": original,
                "updated": updated,
            }
        )

    modified_files: list[str] = sorted(p.relative_to(deck_path).as_posix() for p in dirty_files)
    if manifest_dirty:
        modified_files.append("yf-deck.json")

    if not dry_run:
        for path in sorted(dirty_files):
            _atomic_write_text(path, file_buffers[path])
        if manifest_dirty:
            _atomic_write_text(
                manifest_path,
                json.dumps(manifest, ensure_ascii=False, indent=2) + "\n",
            )

    sorted_pages = sorted(target_pages)
    return {
        "ok": True,
        "dry_run": bool(dry_run),
        "applied_count": applied_count,
        "modified_files": modified_files,
        "target_slides": sorted_pages,
        "only_slides_arg": ",".join(str(p) for p in sorted_pages),
        "diffs": diffs,
    }


def main(argv: list[str] | None = None) -> int:
    """CLI 入口。"""
    parser = argparse.ArgumentParser(
        description="将 text-edits.json 的改字记录安全回写到 yf-ppt 幻灯片 HTML 与 yf-deck.json"
    )
    parser.add_argument("deck_dir", help="yf-ppt 演示文稿目录路径")
    parser.add_argument("--edits", required=True, help="text-edits.json 文件路径")
    parser.add_argument("--dry-run", action="store_true", help="仅校验并输出摘要，不落盘写入")
    parser.add_argument("--allow-multi", action="store_true", help="允许单条 edit 命中多处")
    parser.add_argument("--json", action="store_true", help="以 JSON 格式输出结果")
    args = parser.parse_args(argv)

    try:
        result = apply_text_edits_to_deck(
            args.deck_dir,
            args.edits,
            dry_run=args.dry_run,
            strict_unique=not args.allow_multi,
        )
    except Exception as exc:
        err_payload = {"ok": False, "error": str(exc)}
        if args.json:
            print(json.dumps(err_payload, ensure_ascii=False, indent=2))
        else:
            print(f"ERROR: {exc}", file=sys.stderr)
        return 1

    if args.json:
        print(json.dumps(result, ensure_ascii=False, indent=2))
    else:
        mode = "[DRY-RUN] " if result["dry_run"] else ""
        print(
            f"{mode}已应用 {result['applied_count']} 处修改，"
            f"涉及 {len(result['modified_files'])} 个文件，"
            f"--only-slides={result['only_slides_arg']}"
        )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
