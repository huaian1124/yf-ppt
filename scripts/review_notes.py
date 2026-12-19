#!/usr/bin/env python3
"""解析离线网页审阅台 `C` 键导出的 `review-notes.json`（100% 纯标准库，兼容 `python -S`）。

将用户浏览器中框选的批注坐标（归一化 `bbox_pct` 0..100）与意见转换为：
1. `--only-slides` 增量重建页码集合（自动去重排序与越界保护）；
2. 供 Agent 定点修稿的结构化中文逐页清单。
"""
from __future__ import annotations

import argparse
import json
from pathlib import Path
from typing import Any


def parse_review_notes_payload(data: Any, *, total_slides: int | None = None) -> dict[str, Any]:
    """校验并规范化 `yf-review-notes/v1`（C 键批注）或 `yf-text-edits/v1`（E 键直改）字典。"""
    if not isinstance(data, dict):
        raise ValueError("review-notes.json 根节点必须为 JSON 对象。")

    # 兼容 v4.1 E 键浏览器直改导出的 yf-text-edits/v1
    if isinstance(data.get("edits"), list) and "notes" not in data:
        notes: list[dict[str, Any]] = []
        pages: set[int] = set()
        for idx, item in enumerate(data["edits"], 1):
            if not isinstance(item, dict):
                raise ValueError(f"第 {idx} 条直改记录必须为对象。")
            raw_page = item.get("page")
            if isinstance(raw_page, bool) or not isinstance(raw_page, (int, float)) or int(raw_page) < 1:
                raise ValueError(f"第 {idx} 条直改页码无效：{raw_page!r}")
            page = int(raw_page)
            if total_slides is not None and page > total_slides:
                raise ValueError(f"第 {idx} 条直改页码越界：{page}（全稿共 {total_slides} 页）")
            orig = str(item.get("original") or "").strip()
            upd = str(item.get("updated") or "").strip()
            if not upd:
                raise ValueError(f"第 {idx} 条直改（P{page}）缺少修改后文本。")
            pages.add(page)
            notes.append({
                "id": str(item.get("id") or f"e-{idx}"),
                "slide_id": str(item.get("slide_id") or f"slide-{page:02d}"),
                "page": page,
                "bbox_pct": [0.0, 0.0, 100.0, 100.0],
                "comment": f"直改文案：「{orig[:24]}」→「{upd[:48]}」",
                "original": orig,
                "updated": upd,
                "created_at": str(item.get("created_at") or ""),
            })
        sorted_pages = sorted(pages)
        return {
            "schema": str(data.get("schema") or "yf-text-edits/v1"),
            "title": str(data.get("title") or ""),
            "target_slides": sorted_pages,
            "only_slides_arg": ",".join(str(p) for p in sorted_pages),
            "notes": notes,
        }

    raw_notes = data.get("notes")
    if not isinstance(raw_notes, list):
        raise ValueError("review-notes.json 缺少合法的 notes 列表。")

    notes: list[dict[str, Any]] = []
    pages: set[int] = set()
    for idx, item in enumerate(raw_notes, 1):
        if not isinstance(item, dict):
            raise ValueError(f"第 {idx} 条批注必须为对象。")
        raw_page = item.get("page")
        if isinstance(raw_page, bool) or not isinstance(raw_page, (int, float)) or int(raw_page) < 1:
            raise ValueError(f"第 {idx} 条批注页码无效：{raw_page!r}")
        page = int(raw_page)
        if total_slides is not None and page > total_slides:
            raise ValueError(f"第 {idx} 条批注页码越界：{page}（全稿共 {total_slides} 页）")
        raw_bbox = item.get("bbox_pct") or [0.0, 0.0, 0.0, 0.0]
        if not isinstance(raw_bbox, (list, tuple)) or len(raw_bbox) != 4:
            raise ValueError(f"第 {idx} 条批注 bbox_pct 必须为 4 元数组。")
        bbox = [round(max(0.0, min(100.0, float(v))), 2) for v in raw_bbox]
        comment = str(item.get("comment") or "").strip()
        if not comment:
            raise ValueError(f"第 {idx} 条批注（P{page}）缺少意见文本。")
        pages.add(page)
        notes.append(
            {
                "id": str(item.get("id") or f"n-{idx}"),
                "page": page,
                "bbox_pct": bbox,
                "comment": comment,
                "created_at": str(item.get("created_at") or ""),
            }
        )

    # 兼容手写仅给 target_slides 的精简清单
    for extra in data.get("target_slides") or []:
        if not isinstance(extra, bool) and isinstance(extra, (int, float)) and int(extra) >= 1:
            p = int(extra)
            if total_slides is None or p <= total_slides:
                pages.add(p)

    sorted_pages = sorted(pages)
    return {
        "schema": str(data.get("schema") or "yf-review-notes/v1"),
        "title": str(data.get("title") or ""),
        "target_slides": sorted_pages,
        "only_slides_arg": ",".join(str(p) for p in sorted_pages),
        "notes": notes,
    }


def load_review_notes(path: Path | str, *, total_slides: int | None = None) -> dict[str, Any]:
    """从磁盘读取并校验 `review-notes.json`。"""
    p = Path(path)
    if not p.is_file():
        raise FileNotFoundError(f"未找到批注文件：{p}")
    data = json.loads(p.read_text(encoding="utf-8"))
    return parse_review_notes_payload(data, total_slides=total_slides)


def format_review_checklist(parsed: dict[str, Any]) -> str:
    """将批注整理为紧凑中文逐页修正清单。"""
    notes = parsed.get("notes") or []
    if not notes:
        return "（批注清单为空）"
    lines = [f"共 {len(notes)} 条批注，涉及页码：{parsed.get('only_slides_arg') or '无'}"]
    for item in notes:
        bx, by, bw, bh = item["bbox_pct"]
        lines.append(f"- P{item['page']} [{bx:.1f}%, {by:.1f}%, {bw:.1f}%×{bh:.1f}%]：{item['comment']}")
    return "\n".join(lines)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="解析 deck.html 导出的 review-notes.json 并输出 --only-slides 目标页。")
    parser.add_argument("notes_json", help="review-notes.json 文件路径")
    parser.add_argument("--total-slides", type=int, default=None, help="可选：校验页码上限")
    parser.add_argument("--json", action="store_true", dest="as_json", help="输出规整后的 JSON")
    args = parser.parse_args(argv)
    parsed = load_review_notes(args.notes_json, total_slides=args.total_slides)
    if args.as_json:
        print(json.dumps(parsed, ensure_ascii=False, indent=2))
    else:
        print(format_review_checklist(parsed))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
