#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""JSON 原位无损占位符模板直填器（yf-ppt v4.2.0）。

顶部仅导入 Python 标准库，确保 python -S -c "import fill_pptx_placeholders" 零报错。
python-pptx 仅在 inspect_pptx_slots 与 fill_pptx_placeholders 内部延迟导入。
"""

from __future__ import annotations

import argparse
import copy
import json
import re
import sys
from pathlib import Path
from typing import Any

# 非法 XML 1.0 控制字符过滤正则
ILLEGAL_XML_CHARS_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")


def _sanitize_xml_text(text: str) -> str:
    """清洗文本中非法的 XML 1.0 控制字符。"""
    if text is None:
        return ""
    return ILLEGAL_XML_CHARS_RE.sub("", str(text))


def _is_slide_hidden(slide: Any) -> bool:
    """判断幻灯片是否设置为隐藏（show='0' 或 'false'）。"""
    try:
        show_attr = slide._element.get("show")
        if show_attr is None:
            return False
        return str(show_attr).strip().lower() in {"0", "false"}
    except Exception:
        return False


def _shape_sort_key(shape: Any) -> tuple[int, int, str]:
    """按 top, left 排序，确保槽位顺序稳定确定。"""
    top = int(getattr(shape, "top", 0) or 0)
    left = int(getattr(shape, "left", 0) or 0)
    name = str(getattr(shape, "name", ""))
    return (top, left, name)


def _collect_slide_slots(slide: Any, page: int) -> list[tuple[str, Any, dict[str, Any]]]:
    """收集单页幻灯片的可填充文本形状，自动跳过无文本的纯装饰几何图形，并分配确定性 slot_id。"""
    shapes: list[Any] = []
    for sh in slide.shapes:
        if not getattr(sh, "has_text_frame", False):
            continue
        is_ph = bool(getattr(sh, "is_placeholder", False))
        # 非占位符图形若无任何文本（如装饰细条、色块背景），跳过以防错填与槽位偏移
        if not is_ph and not (sh.text_frame.text or "").strip():
            continue
        shapes.append(sh)
    shapes.sort(key=_shape_sort_key)

    used_ids: dict[str, int] = {}
    results: list[tuple[str, Any, dict[str, Any]]] = []
    textbox_order = 0

    for shape in shapes:
        is_ph = bool(getattr(shape, "is_placeholder", False))
        ph_type_str = ""
        if is_ph:
            ph_fmt = shape.placeholder_format
            ph_idx = int(getattr(ph_fmt, "idx", 0))
            ph_type_str = str(getattr(ph_fmt, "type", ""))
            base_id = f"s{page:02d}_ph{ph_idx}"
        else:
            textbox_order += 1
            base_id = f"s{page:02d}_sh{textbox_order:02d}"

        if base_id in used_ids:
            used_ids[base_id] += 1
            slot_id = f"{base_id}_{used_ids[base_id]}"
        else:
            used_ids[base_id] = 1
            slot_id = base_id

        current_text = shape.text_frame.text if shape.has_text_frame else ""
        meta = {
            "slot_id": slot_id,
            "name": str(getattr(shape, "name", "")),
            "is_placeholder": is_ph,
            "placeholder_type": ph_type_str,
            "current_text": current_text,
            "char_count": len(current_text),
        }
        results.append((slot_id, shape, meta))

    return results


def inspect_pptx_slots(pptx_path: Path | str) -> dict[str, Any]:
    """扫描 PPTX 非隐藏幻灯片中的全部可填充文本槽位。"""
    try:
        from pptx import Presentation  # type: ignore
    except ImportError as exc:
        raise RuntimeError("读取 PPTX 需要安装 python-pptx") from exc

    src = Path(pptx_path)
    if not src.exists():
        raise FileNotFoundError(f"未找到 PPTX 模板文件：{src}")

    prs = Presentation(str(src))
    slides_out: list[dict[str, Any]] = []
    total_slots = 0

    for page_idx, slide in enumerate(prs.slides, start=1):
        if _is_slide_hidden(slide):
            continue
        collected = _collect_slide_slots(slide, page_idx)
        slot_metas = [item[2] for item in collected]
        total_slots += len(slot_metas)
        layout_name = str(getattr(getattr(slide, "slide_layout", None), "name", ""))
        slides_out.append(
            {
                "page": page_idx,
                "layout": layout_name,
                "slots": slot_metas,
            }
        )

    return {
        "schema": "yf-pptx-slots/v1",
        "source": str(src),
        "slide_count": len(slides_out),
        "total_slots": total_slots,
        "slides": slides_out,
    }


def _replace_text_frame_lossless(text_frame: Any, new_text: str) -> None:
    """原位无损替换文本框内容，完整保留 <a:pPr> 与首 run 的 <a:rPr> 样式。"""
    from pptx.oxml.ns import qn  # type: ignore

    cleaned = _sanitize_xml_text(new_text)
    lines = cleaned.split("\n") if cleaned != "" else [""]

    paragraphs = list(text_frame.paragraphs)
    if not paragraphs:
        return

    # 记录首段样式模板（用于需要追加新段落时深拷贝）
    first_p_elem = paragraphs[0]._p
    template_p_pr = first_p_elem.find(qn("a:pPr"))
    template_r_pr = None
    if paragraphs[0].runs:
        first_r_elem = paragraphs[0].runs[0]._r
        template_r_pr = first_r_elem.find(qn("a:rPr"))

    # 逐行原位写入现有段落
    for idx, line in enumerate(lines):
        if idx < len(paragraphs):
            p = paragraphs[idx]
            runs = list(p.runs)
            if runs:
                runs[0].text = line
                for extra_run in runs[1:]:
                    extra_run.text = ""
            else:
                new_run = p.add_run()
                new_run.text = line
                if template_r_pr is not None:
                    new_run._r.insert(0, copy.deepcopy(template_r_pr))
        else:
            # 新行数多于原段落数时，追加段落并深拷贝 <a:pPr> 与 <a:rPr>
            new_p = text_frame.add_paragraph()
            if template_p_pr is not None:
                existing_p_pr = new_p._p.find(qn("a:pPr"))
                if existing_p_pr is not None:
                    new_p._p.remove(existing_p_pr)
                new_p._p.insert(0, copy.deepcopy(template_p_pr))
            new_run = new_p.add_run()
            new_run.text = line
            if template_r_pr is not None:
                existing_r_pr = new_run._r.find(qn("a:rPr"))
                if existing_r_pr is not None:
                    new_run._r.remove(existing_r_pr)
                new_run._r.insert(0, copy.deepcopy(template_r_pr))

    # 若新行数少于原段落数，清空多余段落的 run 文本而不删除段落节点，保留版式结构
    for idx in range(len(lines), len(paragraphs)):
        p = paragraphs[idx]
        for run in p.runs:
            run.text = ""


def fill_pptx_placeholders(
    src_pptx: Path | str,
    edits: dict[str, Any],
    out_pptx: Path | str,
) -> dict[str, Any]:
    """按 slot_id 原位无损填充 PPTX 占位符与文本框，严禁覆盖源文件。"""
    try:
        from pptx import Presentation  # type: ignore
    except ImportError as exc:
        raise RuntimeError("填充 PPTX 需要安装 python-pptx") from exc

    src = Path(src_pptx)
    dst = Path(out_pptx)
    if not src.exists():
        raise FileNotFoundError(f"未找到源 PPTX 文件：{src}")
    if dst.resolve() == src.resolve():
        raise ValueError(f"严禁覆盖源文件：{src}，请指定不同的输出路径")

    if isinstance(edits, dict) and "replacements" in edits and isinstance(edits["replacements"], dict):
        replacements: dict[str, Any] = edits["replacements"]
    elif isinstance(edits, dict):
        replacements = edits
    else:
        raise ValueError("edits 必须为字典，或包含 replacements 字典字段")

    prs = Presentation(str(src))
    slot_map: dict[str, Any] = {}

    for page_idx, slide in enumerate(prs.slides, start=1):
        if _is_slide_hidden(slide):
            continue
        for slot_id, shape, _meta in _collect_slide_slots(slide, page_idx):
            slot_map[slot_id] = shape

    replaced_slots: list[str] = []
    unmatched_slots: list[str] = []

    for slot_id, new_val in replacements.items():
        shape = slot_map.get(str(slot_id))
        if shape is None:
            unmatched_slots.append(str(slot_id))
            continue
        _replace_text_frame_lossless(shape.text_frame, str(new_val))
        replaced_slots.append(str(slot_id))

    dst.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(dst))

    return {
        "ok": True,
        "source": str(src),
        "out_pptx": str(dst),
        "replaced_count": len(replaced_slots),
        "replaced_slots": replaced_slots,
        "unmatched_slots": unmatched_slots,
    }


def main(argv: list[str] | None = None) -> int:
    """命令行入口。"""
    parser = argparse.ArgumentParser(
        description="JSON 原位无损占位符模板直填器（yf-ppt v4.2.0）"
    )
    subparsers = parser.add_subparsers(dest="command", required=True)

    p_inspect = subparsers.add_parser("inspect", help="扫描 PPTX 文本槽位并输出 JSON")
    p_inspect.add_argument("src", help="源 PPTX 文件路径")
    p_inspect.add_argument("--out", default="", help="可选：将槽位 JSON 写入指定文件")
    p_inspect.add_argument("--compact", action="store_true", help="以紧凑单行 JSON 输出")

    p_fill = subparsers.add_parser("fill", help="按 edits JSON 原位无损填充 PPTX")
    p_fill.add_argument("src", help="源 PPTX 文件路径")
    p_fill.add_argument("--edits", required=True, help="替换映射 JSON 文件路径")
    p_fill.add_argument("--out", required=True, help="输出 PPTX 文件路径（不可与源文件相同）")
    p_fill.add_argument("--compact", action="store_true", help="以紧凑单行 JSON 输出")

    args = parser.parse_args(argv)
    indent = None if args.compact else 2

    try:
        if args.command == "inspect":
            result = inspect_pptx_slots(args.src)
            payload = json.dumps(result, ensure_ascii=False, indent=indent)
            if args.out:
                out_path = Path(args.out)
                out_path.parent.mkdir(parents=True, exist_ok=True)
                out_path.write_text(payload, encoding="utf-8")
            print(payload)
            return 0

        if args.command == "fill":
            edits_path = Path(args.edits)
            if not edits_path.exists():
                raise FileNotFoundError(f"未找到 edits JSON 文件：{edits_path}")
            edits_data = json.loads(edits_path.read_text(encoding="utf-8"))
            result = fill_pptx_placeholders(args.src, edits_data, args.out)
            print(json.dumps(result, ensure_ascii=False, indent=indent))
            return 0

    except Exception as exc:
        print(json.dumps({"ok": False, "error": str(exc)}, ensure_ascii=False), file=sys.stderr)
        return 1

    return 1


if __name__ == "__main__":
    raise SystemExit(main())
