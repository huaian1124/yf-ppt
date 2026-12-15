"""结构化演讲备稿与出版级打印讲义生成器（纯 Python 标准库，兼容 python -S）。

支持：
1. 结构化 notes（字符串或 {"talk", "duration_sec", "cue", "qa"} 对象）格式化写入 PPTX Speaker Notes；
2. 输出零外链、严格 XSS 转义、支持 @media print 分页的独立打印讲义 HTML（含页图、讲稿、时长配速、Q&A 与出处）。
"""
from __future__ import annotations

import argparse
import base64
from html import escape
import json
import math
import os
from pathlib import Path
import re
from typing import Any

_XML_CTRL_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")


def _clean(raw: Any) -> str:
    return _XML_CTRL_RE.sub("", str(raw if raw is not None else ""))


def _safe_duration(raw: Any) -> int | None:
    if isinstance(raw, bool) or raw is None:
        return None
    try:
        v = float(raw)
        if math.isfinite(v) and v > 0:
            return min(7200, max(1, int(round(v))))
    except (TypeError, ValueError):
        pass
    return None


def normalize_slide_notes(entry: dict[str, Any] | None) -> dict[str, Any]:
    """将每页 notes（纯文本或结构化字典）+ sources 归一化为统一备稿结构。"""
    if not isinstance(entry, dict):
        return {"talk": "", "duration_sec": None, "cue": "", "qa": [], "sources": []}
    raw_notes = entry.get("notes")
    talk = ""
    duration_sec = _safe_duration(entry.get("duration_sec"))
    cue = _clean(entry.get("cue") or "").strip()
    qa_list: list[str] = []

    if isinstance(raw_notes, dict):
        talk = _clean(raw_notes.get("talk") or raw_notes.get("script") or raw_notes.get("text") or "").strip()
        duration_sec = _safe_duration(raw_notes.get("duration_sec")) or duration_sec
        cue = _clean(raw_notes.get("cue") or cue).strip()
        raw_qa = raw_notes.get("qa")
        if isinstance(raw_qa, (list, tuple)):
            qa_list = [_clean(q).strip() for q in raw_qa if _clean(q).strip()]
        elif isinstance(raw_qa, str) and raw_qa.strip():
            qa_list = [_clean(raw_qa).strip()]
    elif raw_notes is not None:
        talk = _clean(raw_notes).strip()

    raw_entry_qa = entry.get("qa")
    if isinstance(raw_entry_qa, (list, tuple)):
        qa_list.extend(_clean(q).strip() for q in raw_entry_qa if _clean(q).strip() and _clean(q).strip() not in qa_list)
    elif isinstance(raw_entry_qa, str) and _clean(raw_entry_qa).strip():
        q_clean = _clean(raw_entry_qa).strip()
        if q_clean not in qa_list:
            qa_list.append(q_clean)

    raw_sources = entry.get("sources")
    if isinstance(raw_sources, (list, tuple)):
        sources = [_clean(s).strip() for s in raw_sources if _clean(s).strip()]
    elif isinstance(raw_sources, str) and _clean(raw_sources).strip():
        sources = [_clean(raw_sources).strip()]
    else:
        sources = []
    return {
        "talk": talk,
        "duration_sec": duration_sec,
        "cue": cue,
        "qa": qa_list,
        "sources": sources,
    }


def format_speaker_notes_text(entry: dict[str, Any] | None) -> str:
    """将结构化备稿格式化为清晰易读的 PPTX Speaker Notes 纯文本。"""
    norm = normalize_slide_notes(entry)
    blocks: list[str] = []
    if norm["talk"]:
        blocks.append(norm["talk"])
    meta_bits: list[str] = []
    if norm["duration_sec"]:
        meta_bits.append(f"建议时长：{norm['duration_sec']} 秒")
    if norm["cue"]:
        meta_bits.append(f"翻页提示：{norm['cue']}")
    if meta_bits:
        blocks.append(" | ".join(meta_bits))
    if norm["qa"]:
        blocks.append("预埋 Q&A\n" + "\n".join(f"- {q}" for q in norm["qa"]))
    if norm["sources"]:
        blocks.append("资料来源\n" + "\n".join(norm["sources"]))
    return "\n\n".join(blocks)


def _find_slide_image(render_dir: Path | None, page: int) -> Path | None:
    if render_dir is None or not render_dir.is_dir():
        return None
    for pat in (f"pptx-s{page}.png", f"pptx-s{page:02d}.png", f"html-s{page}.png", f"html-s{page:02d}.png", f"s{page:02d}.png", f"slide-{page:02d}.png"):
        cand = render_dir / pat
        if cand.is_file():
            return cand
    return None


def _rel_image_href(img_path: Path, base_dir: Path | None) -> str:
    if base_dir is None:
        return img_path.name
    try:
        rel = os.path.relpath(img_path.resolve(), base_dir.resolve())
        return Path(rel).as_posix()
    except ValueError:
        # Windows 跨盘符场景安全退回标准 file URI
        return img_path.resolve().as_uri()


def build_handout_html(
    meta: dict[str, Any],
    *,
    render_dir: Path | str | None = None,
    embed_images: bool = True,
    base_dir: Path | str | None = None,
) -> str:
    """生成离线独立可打印的演讲讲义 HTML（含页图、讲稿、建议时长、Q&A 与数据出处，全量防 XSS）。"""
    title = _clean(meta.get("title") or "演示文稿讲义").strip()
    slides = meta.get("slides") or []
    rdir = Path(render_dir).resolve() if render_dir else None
    bdir = Path(base_dir).resolve() if base_dir else None

    total_sec = 0
    cards_html: list[str] = []
    for idx, entry in enumerate(slides, start=1):
        norm = normalize_slide_notes(entry if isinstance(entry, dict) else {})
        if norm["duration_sec"]:
            total_sec += norm["duration_sec"]
        s_title = _clean((entry or {}).get("title") or f"第 {idx} 页")
        img_path = _find_slide_image(rdir, idx)
        if img_path is not None:
            if embed_images:
                b64 = base64.b64encode(img_path.read_bytes()).decode("ascii")
                src_attr = f"data:image/png;base64,{b64}"
            else:
                src_attr = escape(_rel_image_href(img_path, bdir), quote=True)
            img_html = f'<div class="thumb"><img src="{src_attr}" alt="P{idx}"/></div>'
        else:
            img_html = f'<div class="thumb thumb-empty">P{idx:02d} · {escape(s_title)}</div>'

        dur_badge = f'<span class="badge">{norm["duration_sec"]}s</span>' if norm["duration_sec"] else ""
        cue_html = f'<p class="cue"><strong>提示：</strong>{escape(norm["cue"])}</p>' if norm["cue"] else ""
        talk_html = (
            "<p class='talk'>" + "<br/>".join(escape(ln) for ln in norm["talk"].splitlines()) + "</p>"
            if norm["talk"]
            else '<p class="talk muted">（本页未填写口播讲稿）</p>'
        )
        qa_html = (
            '<div class="qa"><strong>Q&amp;A 备答</strong><ul>'
            + "".join(f"<li>{escape(q)}</li>" for q in norm["qa"])
            + "</ul></div>"
            if norm["qa"]
            else ""
        )
        src_html = (
            '<div class="sources"><strong>资料与口径：</strong>'
            + " · ".join(escape(s) for s in norm["sources"])
            + "</div>"
            if norm["sources"]
            else ""
        )
        cards_html.append(
            f'<article class="page-card">'
            f'<header><h2><span class="pno">P{idx:02d}</span> {escape(s_title)}</h2>{dur_badge}</header>'
            f'<div class="grid">{img_html}<div class="notes">{talk_html}{cue_html}{qa_html}{src_html}</div></div>'
            f"</article>"
        )

    dur_summary = f" · 预计总时长 {total_sec // 60} 分 {total_sec % 60} 秒" if total_sec > 0 else ""
    return f"""<!doctype html>
<html lang="zh-CN">
<head>
<meta charset="utf-8"/>
<meta name="viewport" content="width=device-width,initial-scale=1"/>
<title>{escape(title)} — 演讲讲义</title>
<style>
  :root {{ --bg:#F6F2EA; --card:#FFFFFF; --ink:#1D1916; --muted:#57534E; --line:#DED8CE; --accent:#B84A27; }}
  * {{ box-sizing:border-box; }}
  body {{ margin:0; padding:32px; background:var(--bg); color:var(--ink); font-family:"Noto Sans SC","Microsoft YaHei",system-ui,sans-serif; line-height:1.6; }}
  .doc-head {{ max-width:1120px; margin:0 auto 24px; padding-bottom:14px; border-bottom:2px solid var(--ink); display:flex; justify-content:space-between; align-items:baseline; }}
  .doc-head h1 {{ margin:0; font-size:28px; }}
  .doc-head .meta {{ color:var(--muted); font-size:14px; }}
  main {{ max-width:1120px; margin:0 auto; display:flex; flex-direction:column; gap:18px; }}
  .page-card {{ background:var(--card); border:1px solid var(--line); border-radius:10px; padding:18px 20px; page-break-inside:avoid; break-inside:avoid; }}
  .page-card header {{ display:flex; justify-content:space-between; align-items:center; margin-bottom:12px; border-bottom:1px solid var(--line); padding-bottom:8px; }}
  .page-card h2 {{ margin:0; font-size:18px; }}
  .pno {{ color:var(--accent); font-variant-numeric:tabular-nums; margin-right:6px; }}
  .badge {{ font-size:13px; color:var(--accent); border:1px solid var(--accent); border-radius:99px; padding:2px 10px; }}
  .grid {{ display:grid; grid-template-columns:420px 1fr; gap:20px; align-items:start; }}
  .thumb img {{ width:100%; height:auto; display:block; border-radius:6px; border:1px solid var(--line); }}
  .thumb-empty {{ aspect-ratio:16/9; background:#EFECE5; border:1px dashed var(--line); border-radius:6px; display:flex; align-items:center; justify-content:center; color:var(--muted); font-size:14px; padding:12px; text-align:center; }}
  .talk {{ margin:0 0 10px; font-size:15px; }}
  .muted {{ color:var(--muted); }}
  .cue {{ margin:6px 0; font-size:14px; color:var(--accent); }}
  .qa {{ margin-top:10px; padding:8px 12px; background:#FAF7F2; border-left:3px solid var(--accent); font-size:14px; }}
  .qa ul {{ margin:4px 0 0; padding-left:18px; }}
  .sources {{ margin-top:10px; font-size:13px; color:var(--muted); }}
  @media print {{ body {{ background:#fff; padding:12mm; }} .page-card {{ box-shadow:none; }} }}
</style>
</head>
<body>
  <header class="doc-head"><h1>{escape(title)}</h1><span class="meta">共 {len(slides)} 页{escape(dur_summary)}</span></header>
  <main>{"".join(cards_html)}</main>
</body>
</html>
"""


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("deck", type=Path, help="项目目录（含 yf-deck.json）")
    parser.add_argument("--render-dir", type=Path, default=None, help="可选：已导出的页面 PNG 目录")
    parser.add_argument("--out", type=Path, default=None, help="输出讲义 HTML 路径（默认 <deck>/dist/handout.html）")
    parser.add_argument("--no-embed", action="store_true", help="不内联 base64 图片（生成相对输出目录的有效路径）")
    args = parser.parse_args(argv)

    deck = args.deck.resolve()
    meta = json.loads((deck / "yf-deck.json").read_text(encoding="utf-8-sig"))
    out_path = args.out.resolve() if args.out else (deck / "dist" / "handout.html")
    out_path.parent.mkdir(parents=True, exist_ok=True)
    html = build_handout_html(
        meta,
        render_dir=args.render_dir,
        embed_images=not args.no_embed,
        base_dir=out_path.parent,
    )
    out_path.write_text(html, encoding="utf-8")
    print(json.dumps({"ok": True, "out": str(out_path), "slides": len(meta.get("slides") or [])}, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
