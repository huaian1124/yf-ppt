#!/usr/bin/env python3
"""yf-ppt v4.1.0 封面风格盲选台（100% 纯标准库，兼容 python -S）。"""

from __future__ import annotations

import argparse
import html
import json
import sys
from pathlib import Path
from typing import Any

STYLE_PRESETS: tuple[dict[str, Any], ...] = (
    {
        "id": "cinema-dusk",
        "name": "暮色映画",
        "tagline": "深靛灰底色与鎏金强调，搭配衬线大标与氛围光晕。",
        "best_for": "发布会 / 年度复盘 / 高端汇报",
        "palette": "dusk-gold",
        "bg": "#12151C",
        "surface": "#1B202B",
        "ink": "#F4F1EA",
        "muted": "#A7AFBE",
        "accent": "#C9A46A",
        "hairline": "rgba(201, 164, 106, 0.28)",
        "is_dark": True,
        "font_display": "'Georgia', 'Noto Serif SC', 'Songti SC', serif",
        "font_sans": "'PingFang SC', 'Microsoft YaHei', 'Noto Sans SC', system-ui, sans-serif",
        "grid_style": "glow",
    },
    {
        "id": "xuan-paper",
        "name": "暖宣墨韵",
        "tagline": "暖宣纸质感与朱砂印章框，兼具书卷气质与理性留白。",
        "best_for": "学术答辩 / 人文研究 / 深度报告",
        "palette": "xuan-vermilion",
        "bg": "#F5F0E6",
        "surface": "#FBF8F1",
        "ink": "#231F1A",
        "muted": "#6C6256",
        "accent": "#A83B2D",
        "hairline": "rgba(168, 59, 45, 0.28)",
        "is_dark": False,
        "font_display": "'Songti SC', 'Noto Serif SC', 'Georgia', serif",
        "font_sans": "'PingFang SC', 'Microsoft YaHei', 'Noto Sans SC', system-ui, sans-serif",
        "grid_style": "seal",
    },
    {
        "id": "apple-mist",
        "name": "银雾澄光",
        "tagline": "银雾白画布与雾蓝数据条，极简克制且层次清晰。",
        "best_for": "商业方案 / 产品汇报 / 数据洞察",
        "palette": "mist-blue",
        "bg": "#F6F7F9",
        "surface": "#FFFFFF",
        "ink": "#111827",
        "muted": "#64748B",
        "accent": "#2F5D7C",
        "hairline": "rgba(15, 23, 42, 0.10)",
        "is_dark": False,
        "font_display": "'SF Pro Display', 'PingFang SC', 'Microsoft YaHei', system-ui, sans-serif",
        "font_sans": "'SF Pro Text', 'PingFang SC', 'Microsoft YaHei', system-ui, sans-serif",
        "grid_style": "minimal",
    },
    {
        "id": "swiss-grid",
        "name": "瑞士网格",
        "tagline": "冷白纸与克莱因蓝强对比，极细 24px 网格点阵与无衬线张力。",
        "best_for": "工程架构 / AI 技术 / 数据大字报",
        "palette": "swiss-klein",
        "bg": "#F7F7F5",
        "surface": "#FFFFFF",
        "ink": "#111111",
        "muted": "#525252",
        "accent": "#002FA7",
        "hairline": "rgba(17, 17, 17, 0.14)",
        "is_dark": False,
        "font_display": "'Helvetica Neue', 'Arial', 'PingFang SC', 'Noto Sans SC', sans-serif",
        "font_sans": "'Helvetica Neue', 'Arial', 'PingFang SC', 'Noto Sans SC', sans-serif",
        "grid_style": "swiss-dot",
    },
)

_PRESET_MAP: dict[str, dict[str, Any]] = {item["id"]: item for item in STYLE_PRESETS}


def _normalize_points(points: list[str] | None) -> list[str]:
    """清洗要点列表，最多保留 3 条，缺失时填入克制的默认占位要点。"""
    cleaned = [str(p).strip() for p in (points or []) if str(p).strip()]
    if not cleaned:
        return ["核心目标与阶段边界", "关键路径与量化收益", "风险控制与落地节奏"]
    return cleaned[:3]


def _resolve_styles(styles: list[str] | None) -> list[dict[str, Any]]:
    """校验并筛选要渲染的风格预设列表。"""
    if not styles:
        return list(STYLE_PRESETS)
    selected: list[dict[str, Any]] = []
    for sid in styles:
        key = str(sid).strip()
        if key not in _PRESET_MAP:
            raise ValueError(f"未知的风格 ID: {key!r}，可选值: {', '.join(_PRESET_MAP)}")
        if key not in {item["id"] for item in selected}:
            selected.append(_PRESET_MAP[key])
    if not selected:
        raise ValueError("styles 列表不能为空")
    return selected


def _build_stage_decor_html(style_id: str) -> str:
    """为不同视觉方向生成纯 CSS/HTML 专属装饰元素。"""
    if style_id == "cinema-dusk":
        return (
            '<div class="decor decor-dusk-glow" aria-hidden="true"></div>'
            '<div class="decor decor-dusk-line" aria-hidden="true"></div>'
        )
    if style_id == "xuan-paper":
        return (
            '<div class="decor decor-xuan-frame" aria-hidden="true"></div>'
            '<div class="decor decor-xuan-seal" aria-hidden="true"><span>印</span></div>'
        )
    if style_id == "apple-mist":
        return (
            '<div class="decor decor-mist-bars" aria-hidden="true">'
            '<i class="b1"></i><i class="b2"></i><i class="b3"></i>'
            '</div>'
        )
    if style_id == "swiss-grid":
        return (
            '<div class="decor decor-swiss-corner" aria-hidden="true"></div>'
            '<div class="decor decor-swiss-index" aria-hidden="true">01 / GRID</div>'
        )
    return ""


def _safe_json_for_script(data: Any) -> str:
    """将 Python 数据安全序列化到内联 script 标签，防止 </script> 注入。"""
    return (
        json.dumps(data, ensure_ascii=False)
        .replace("<", "\\u003c")
        .replace(">", "\\u003e")
        .replace("&", "\\u0026")
    )


def render_style_preview_html(
    title: str,
    subtitle: str = "",
    points: list[str] | None = None,
    *,
    eyebrow: str = "",
    styles: list[str] | None = None,
) -> str:
    """生成独立单文件离线封面风格盲选台 HTML（零外部依赖，防 XSS）。"""
    clean_title = str(title or "未命名演示文稿").strip() or "未命名演示文稿"
    clean_subtitle = str(subtitle or "").strip()
    clean_eyebrow = str(eyebrow or "YF-PPT v4.1.0 · 视觉方向盲选").strip()
    clean_points = _normalize_points(points)
    chosen_presets = _resolve_styles(styles)

    esc_title = html.escape(clean_title, quote=True)
    esc_subtitle = html.escape(clean_subtitle, quote=True)
    esc_eyebrow = html.escape(clean_eyebrow, quote=True)

    cards_html: list[str] = []
    for idx, preset in enumerate(chosen_presets, start=1):
        sid = preset["id"]
        esc_sid = html.escape(sid, quote=True)
        esc_name = html.escape(preset["name"], quote=True)
        esc_tagline = html.escape(preset["tagline"], quote=True)
        esc_best_for = html.escape(preset["best_for"], quote=True)
        esc_bg = html.escape(preset["bg"], quote=True)
        esc_surface = html.escape(preset["surface"], quote=True)
        esc_ink = html.escape(preset["ink"], quote=True)
        esc_muted = html.escape(preset["muted"], quote=True)
        esc_accent = html.escape(preset["accent"], quote=True)
        esc_hairline = html.escape(preset["hairline"], quote=True)
        esc_font_display = html.escape(preset["font_display"], quote=True)
        esc_font_sans = html.escape(preset["font_sans"], quote=True)
        esc_grid_style = html.escape(preset["grid_style"], quote=True)
        selected_cls = " is-selected" if idx == 1 else ""

        point_items = "".join(
            f'<li class="stage-point"><span class="dot"></span><span>{html.escape(pt, quote=True)}</span></li>'
            for pt in clean_points
        )
        subtitle_html = (
            f'<p class="stage-subtitle">{esc_subtitle}</p>' if clean_subtitle else ""
        )
        decor_html = _build_stage_decor_html(sid)

        style_vars = (
            f"--bg:{esc_bg};--surface:{esc_surface};--ink:{esc_ink};"
            f"--muted:{esc_muted};--accent:{esc_accent};--hairline:{esc_hairline};"
            f"--font-display:{esc_font_display};--font-sans:{esc_font_sans};"
        )

        card = f"""<article class="style-card{selected_cls}" role="button" tabindex="0" data-style-id="{esc_sid}" data-index="{idx}" aria-pressed="{'true' if idx == 1 else 'false'}" style="{style_vars}">
  <div class="stage stage-{esc_sid}" data-grid="{esc_grid_style}">
    {decor_html}
    <div class="stage-inner">
      <div class="stage-eyebrow">{esc_eyebrow}</div>
      <h2 class="stage-title">{esc_title}</h2>
      {subtitle_html}
      <ul class="stage-points">{point_items}</ul>
    </div>
    <div class="stage-keycap" aria-hidden="true">{idx}</div>
  </div>
  <div class="card-meta">
    <div class="card-head">
      <div>
        <h3 class="card-title">{esc_name}</h3>
        <p class="card-tagline">{esc_tagline}</p>
      </div>
      <span class="status-pill">已选中</span>
    </div>
    <div class="card-foot">
      <div class="swatches" aria-label="配色板">
        <span class="swatch" style="background:{esc_bg}" title="背景 {esc_bg}"></span>
        <span class="swatch" style="background:{esc_surface}" title="表面 {esc_surface}"></span>
        <span class="swatch" style="background:{esc_ink}" title="正文 {esc_ink}"></span>
        <span class="swatch" style="background:{esc_accent}" title="强调 {esc_accent}"></span>
      </div>
      <span class="best-for">{esc_best_for}</span>
    </div>
  </div>
</article>"""
        cards_html.append(card)

    bootstrap_payload = {
        "title": clean_title,
        "styles": [
            {
                "id": p["id"],
                "name": p["name"],
                "palette": p["palette"],
                "atmosphere": "dark" if p["is_dark"] else "light",
                "grid_style": p["grid_style"],
            }
            for p in chosen_presets
        ],
    }
    bootstrap_json = _safe_json_for_script(bootstrap_payload)
    cards_markup = "\n".join(cards_html)

    return f"""<!doctype html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>封面风格盲选台 · {esc_title}</title>
<style>
:root {{
  color-scheme: light;
  --page-bg: #eef0f3;
  --page-ink: #111827;
  --page-muted: #526071;
  --card-bg: #ffffff;
  --card-border: rgba(15, 23, 42, 0.10);
  --select-ring: #0f172a;
}}
* {{ box-sizing: border-box; }}
html, body {{ margin: 0; padding: 0; }}
body {{
  background: var(--page-bg);
  color: var(--page-ink);
  font-family: "PingFang SC", "Microsoft YaHei", "Noto Sans SC", system-ui, -apple-system, sans-serif;
  line-height: 1.5;
  padding-bottom: 32px;
}}
.page-header {{
  max-width: 1360px;
  margin: 0 auto;
  padding: 28px 24px 14px;
  display: flex;
  flex-wrap: wrap;
  align-items: flex-end;
  justify-content: space-between;
  gap: 12px;
}}
.page-eyebrow {{
  font-size: 12px;
  letter-spacing: 0.12em;
  text-transform: uppercase;
  color: var(--page-muted);
  margin: 0 0 6px;
}}
.page-title {{
  font-size: clamp(22px, 2.4vw, 30px);
  margin: 0;
  letter-spacing: -0.02em;
}}
.page-hint {{
  font-size: 13px;
  color: var(--page-muted);
  margin: 0;
}}
.kbd {{
  display: inline-block;
  min-width: 22px;
  padding: 1px 6px;
  border-radius: 5px;
  background: #fff;
  border: 1px solid rgba(15, 23, 42, 0.18);
  font-size: 12px;
  text-align: center;
  color: #111827;
}}
.grid {{
  max-width: 1360px;
  margin: 0 auto;
  padding: 8px 24px 28px;
  display: grid;
  grid-template-columns: repeat(2, minmax(0, 1fr));
  gap: 22px;
}}
@media (max-width: 900px) {{
  .grid {{ grid-template-columns: 1fr; }}
}}
.style-card {{
  background: var(--card-bg);
  border: 1px solid var(--card-border);
  border-radius: 16px;
  overflow: hidden;
  cursor: pointer;
  transition: transform 180ms ease, box-shadow 180ms ease, border-color 180ms ease;
  display: flex;
  flex-direction: column;
  outline: none;
}}
.style-card:hover {{
  transform: translateY(-2px);
  box-shadow: 0 14px 32px rgba(15, 23, 42, 0.10);
}}
.style-card:focus-visible {{
  box-shadow: 0 0 0 3px rgba(0, 47, 167, 0.35);
}}
.style-card.is-selected {{
  border-color: var(--accent);
  box-shadow: 0 0 0 2px var(--accent), 0 16px 36px rgba(15, 23, 42, 0.12);
}}
.stage {{
  position: relative;
  aspect-ratio: 16 / 9;
  width: 100%;
  background: var(--bg);
  color: var(--ink);
  overflow: hidden;
  font-family: var(--font-sans);
}}
.stage-inner {{
  position: relative;
  z-index: 2;
  height: 100%;
  padding: 8% 8.5%;
  display: flex;
  flex-direction: column;
  justify-content: center;
}}
.stage-eyebrow {{
  font-size: clamp(9px, 0.78vw, 12px);
  letter-spacing: 0.14em;
  text-transform: uppercase;
  color: var(--accent);
  font-weight: 600;
  margin-bottom: 10px;
}}
.stage-title {{
  margin: 0;
  font-family: var(--font-display);
  font-size: clamp(19px, 2.25vw, 34px);
  line-height: 1.18;
  letter-spacing: -0.02em;
  max-width: 92%;
  text-wrap: balance;
  display: -webkit-box;
  -webkit-line-clamp: 2;
  -webkit-box-orient: vertical;
  overflow: hidden;
}}
.stage-subtitle {{
  margin: 10px 0 0;
  font-size: clamp(11px, 0.96vw, 14px);
  color: var(--muted);
  max-width: 82%;
  display: -webkit-box;
  -webkit-line-clamp: 2;
  -webkit-box-orient: vertical;
  overflow: hidden;
}}
.stage-points {{
  list-style: none;
  margin: 16px 0 0;
  padding: 12px 0 0;
  border-top: 1px solid var(--hairline);
  display: grid;
  grid-template-columns: repeat(3, minmax(0, 1fr));
  gap: 10px;
}}
.stage-point {{
  display: flex;
  align-items: center;
  gap: 6px;
  font-size: clamp(9px, 0.76vw, 11.5px);
  color: var(--muted);
  white-space: nowrap;
  overflow: hidden;
  text-overflow: ellipsis;
}}
.stage-point .dot {{
  width: 6px;
  height: 6px;
  border-radius: 50%;
  background: var(--accent);
  flex: 0 0 auto;
}}
.stage-keycap {{
  position: absolute;
  top: 12px;
  right: 12px;
  z-index: 3;
  width: 24px;
  height: 24px;
  border-radius: 6px;
  font-size: 12px;
  font-weight: 600;
  display: grid;
  place-items: center;
  color: var(--ink);
  background: var(--surface);
  border: 1px solid var(--hairline);
  opacity: 0.86;
}}
.decor {{ position: absolute; pointer-events: none; z-index: 1; }}
.stage-cinema-dusk {{
  background:
    radial-gradient(circle at 82% 20%, rgba(201, 164, 106, 0.24), transparent 46%),
    radial-gradient(circle at 12% 88%, rgba(56, 78, 128, 0.28), transparent 48%),
    var(--bg);
}}
.decor-dusk-glow {{
  right: -8%;
  bottom: -24%;
  width: 58%;
  height: 82%;
  border-radius: 50%;
  background: radial-gradient(circle, rgba(201, 164, 106, 0.16), transparent 68%);
}}
.decor-dusk-line {{
  left: 8.5%;
  top: 14%;
  width: 48px;
  height: 2px;
  background: var(--accent);
}}
.stage-xuan-paper {{
  background:
    linear-gradient(135deg, rgba(255, 255, 255, 0.36), rgba(226, 214, 194, 0.24)),
    var(--bg);
}}
.decor-xuan-frame {{
  inset: 14px;
  border: 1px solid rgba(168, 59, 45, 0.28);
}}
.decor-xuan-seal {{
  right: 7%;
  top: 14%;
  width: 34px;
  height: 34px;
  border: 2px solid var(--accent);
  color: var(--accent);
  display: grid;
  place-items: center;
  font-family: var(--font-display);
  font-size: 15px;
  font-weight: 700;
  transform: rotate(-3deg);
  opacity: 0.9;
}}
.stage-apple-mist {{
  background:
    radial-gradient(circle at 88% 14%, rgba(47, 93, 124, 0.10), transparent 42%),
    linear-gradient(180deg, #fafbfc 0%, var(--bg) 100%);
}}
.decor-mist-bars {{
  right: 8%;
  top: 18%;
  display: flex;
  align-items: flex-end;
  gap: 5px;
  height: 34px;
}}
.decor-mist-bars i {{
  display: block;
  width: 7px;
  border-radius: 3px;
  background: var(--accent);
}}
.decor-mist-bars .b1 {{ height: 14px; opacity: 0.35; }}
.decor-mist-bars .b2 {{ height: 24px; opacity: 0.65; }}
.decor-mist-bars .b3 {{ height: 34px; opacity: 0.95; }}
.stage-swiss-grid {{
  background-color: var(--bg);
  background-image:
    radial-gradient(rgba(17, 17, 17, 0.18) 1px, transparent 1px),
    linear-gradient(to right, rgba(17, 17, 17, 0.05) 1px, transparent 1px),
    linear-gradient(to bottom, rgba(17, 17, 17, 0.05) 1px, transparent 1px);
  background-size: 24px 24px, 24px 24px, 24px 24px;
}}
.stage-swiss-grid .stage-title {{
  font-weight: 800;
  letter-spacing: -0.04em;
}}
.decor-swiss-corner {{
  top: 0;
  left: 0;
  width: 100%;
  height: 5px;
  background: var(--accent);
}}
.decor-swiss-index {{
  right: 8%;
  top: 14%;
  background: var(--accent);
  color: #ffffff;
  font-size: 10px;
  font-weight: 700;
  letter-spacing: 0.1em;
  padding: 4px 8px;
}}
.card-meta {{
  padding: 15px 18px 16px;
  display: flex;
  flex-direction: column;
  gap: 12px;
}}
.card-head {{
  display: flex;
  align-items: flex-start;
  justify-content: space-between;
  gap: 12px;
}}
.card-title {{
  margin: 0;
  font-size: 16px;
  font-weight: 700;
  color: #111827;
}}
.card-tagline {{
  margin: 4px 0 0;
  font-size: 12.5px;
  color: #526071;
}}
.status-pill {{
  flex: 0 0 auto;
  font-size: 11px;
  font-weight: 600;
  padding: 3px 9px;
  border-radius: 999px;
  background: var(--accent);
  color: #ffffff;
  opacity: 0;
  transform: scale(0.92);
  transition: opacity 150ms ease, transform 150ms ease;
}}
.style-card.is-selected .status-pill {{
  opacity: 1;
  transform: scale(1);
}}
.card-foot {{
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 10px;
  flex-wrap: wrap;
}}
.swatches {{
  display: flex;
  align-items: center;
  gap: 6px;
}}
.swatch {{
  width: 14px;
  height: 14px;
  border-radius: 50%;
  border: 1px solid rgba(15, 23, 42, 0.18);
}}
.best-for {{
  font-size: 12px;
  color: #475569;
}}
.decision-bar {{
  position: static;
  max-width: 1312px;
  margin: 0 auto;
  border-radius: 14px;
  background: rgba(17, 24, 39, 0.96);
  color: #f8fafc;
  border: 1px solid rgba(255, 255, 255, 0.12);
  box-shadow: 0 12px 32px rgba(15, 23, 42, 0.18);
}}
.decision-inner {{
  max-width: 1360px;
  margin: 0 auto;
  padding: 12px 24px;
  display: grid;
  grid-template-columns: minmax(0, 1fr) auto;
  align-items: center;
  gap: 16px;
}}
.json-preview {{
  margin: 0;
  padding: 10px 12px;
  background: rgba(255, 255, 255, 0.08);
  border: 1px solid rgba(255, 255, 255, 0.12);
  border-radius: 10px;
  font-family: ui-monospace, SFMono-Regular, Menlo, Consolas, monospace;
  font-size: 12px;
  line-height: 1.45;
  color: #e2e8f0;
  overflow-x: auto;
  white-space: pre;
}}
.actions {{
  display: flex;
  flex-wrap: wrap;
  gap: 8px;
}}
.btn {{
  appearance: none;
  border: 1px solid rgba(255, 255, 255, 0.20);
  background: rgba(255, 255, 255, 0.10);
  color: #ffffff;
  border-radius: 9px;
  padding: 9px 14px;
  font-size: 13px;
  font-weight: 600;
  cursor: pointer;
  transition: background 140ms ease, transform 120ms ease;
}}
.btn:hover {{ background: rgba(255, 255, 255, 0.18); }}
.btn:active {{ transform: translateY(1px); }}
.btn-primary {{
  background: #f8fafc;
  color: #0f172a;
  border-color: #f8fafc;
}}
.btn-primary:hover {{ background: #e2e8f0; }}
.toast {{
  font-size: 12px;
  color: #93c5fd;
  min-height: 16px;
  margin-top: 4px;
}}
@media (max-width: 820px) {{
  body {{ padding-bottom: 220px; }}
  .decision-inner {{ grid-template-columns: 1fr; }}
}}
</style>
</head>
<body>
  <header class="page-header">
    <div>
      <p class="page-eyebrow">{esc_eyebrow}</p>
      <h1 class="page-title">封面风格盲选台</h1>
    </div>
    <p class="page-hint">点击卡片或按数字键 <span class="kbd">1</span>–<span class="kbd">4</span> 切换视觉方向</p>
  </header>

  <main class="grid" id="style-grid">
    {cards_markup}
  </main>

  <footer class="decision-bar" aria-live="polite">
    <div class="decision-inner">
      <div>
        <pre class="json-preview" id="choice-json"></pre>
        <div class="toast" id="toast-msg"></div>
      </div>
      <div class="actions">
        <button type="button" class="btn btn-primary" id="btn-copy">复制选中配置 JSON</button>
        <button type="button" class="btn" id="btn-export">导出 style-choice.json</button>
      </div>
    </div>
  </footer>

  <script>
  (function () {{
    const BOOTSTRAP = {bootstrap_json};
    const cards = Array.from(document.querySelectorAll('.style-card'));
    const jsonEl = document.getElementById('choice-json');
    const toastEl = document.getElementById('toast-msg');
    const copyBtn = document.getElementById('btn-copy');
    const exportBtn = document.getElementById('btn-export');

    const styleById = new Map(BOOTSTRAP.styles.map((item) => [item.id, item]));
    let selectedId = BOOTSTRAP.styles[0] ? BOOTSTRAP.styles[0].id : '';
    let toastTimer = null;

    function showToast(msg) {{
      toastEl.textContent = msg;
      if (toastTimer) clearTimeout(toastTimer);
      toastTimer = setTimeout(() => {{ toastEl.textContent = ''; }}, 2200);
    }}

    function getChoice() {{
      const current = styleById.get(selectedId) || BOOTSTRAP.styles[0];
      return {{
        schema: 'yf-style-choice/v1',
        style_id: current.id,
        palette: current.palette,
        atmosphere: current.atmosphere,
        title: BOOTSTRAP.title,
      }};
    }}

    function render() {{
      cards.forEach((card) => {{
        const active = card.getAttribute('data-style-id') === selectedId;
        card.classList.toggle('is-selected', active);
        card.setAttribute('aria-pressed', active ? 'true' : 'false');
      }});
      jsonEl.textContent = JSON.stringify(getChoice(), null, 2);
    }}

    function select(id) {{
      if (!styleById.has(id)) return false;
      selectedId = id;
      render();
      return true;
    }}

    function listStyles() {{
      return BOOTSTRAP.styles.map((item) => ({{ ...item }}));
    }}

    cards.forEach((card) => {{
      card.addEventListener('click', () => {{ select(card.getAttribute('data-style-id')); }});
      card.addEventListener('keydown', (ev) => {{
        if (ev.key === 'Enter' || ev.key === ' ') {{
          ev.preventDefault();
          select(card.getAttribute('data-style-id'));
        }}
      }});
    }});

    document.addEventListener('keydown', (ev) => {{
      if (ev.altKey || ev.ctrlKey || ev.metaKey) return;
      const idx = parseInt(ev.key, 10);
      if (idx >= 1 && idx <= 4 && idx <= BOOTSTRAP.styles.length) {{
        const target = BOOTSTRAP.styles[idx - 1];
        if (target) {{ select(target.id); showToast('已切换到：' + target.name); }}
      }}
    }});

    copyBtn.addEventListener('click', async () => {{
      const text = JSON.stringify(getChoice(), null, 2);
      try {{
        if (navigator.clipboard && navigator.clipboard.writeText) {{
          await navigator.clipboard.writeText(text);
        }} else {{
          const ta = document.createElement('textarea');
          ta.value = text;
          ta.style.position = 'fixed';
          ta.style.opacity = '0';
          document.body.appendChild(ta);
          ta.select();
          document.execCommand('copy');
          document.body.removeChild(ta);
        }}
        showToast('已复制选中配置 JSON 到剪贴板');
      }} catch (err) {{
        showToast('复制失败，请手动选中上方配置文本');
      }}
    }});

    exportBtn.addEventListener('click', () => {{
      const text = JSON.stringify(getChoice(), null, 2) + '\\n';
      const blob = new Blob([text], {{ type: 'application/json;charset=utf-8' }});
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = 'style-choice.json';
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      setTimeout(() => URL.revokeObjectURL(url), 500);
      showToast('已导出 style-choice.json');
    }});

    window.stylePreviewApi = {{ select, getChoice, listStyles }};
    render();
  }})();
  </script>
</body>
</html>
"""


def _load_deck_defaults(target_dir: Path) -> tuple[str | None, str | None, list[str] | None]:
    """从 target_dir/yf-deck.json 读取默认标题、副标题与前 3 页标题。"""
    deck_path = target_dir / "yf-deck.json"
    if not deck_path.is_file():
        return None, None, None
    try:
        data = json.loads(deck_path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return None, None, None
    if not isinstance(data, dict):
        return None, None, None

    deck_title = str(data.get("title", "")).strip() or None
    deck_subtitle = str(data.get("subtitle", "")).strip() or None
    slides = data.get("slides")
    deck_points: list[str] = []
    if isinstance(slides, list):
        for slide in slides:
            if isinstance(slide, dict):
                st = str(slide.get("title", "")).strip()
                if st:
                    deck_points.append(st)
            if len(deck_points) >= 3:
                break
    return deck_title, deck_subtitle, (deck_points or None)


def build_style_preview(
    target_dir: Path | str,
    *,
    title: str | None = None,
    subtitle: str | None = None,
    points: list[str] | None = None,
    eyebrow: str = "",
    out_name: str = "style-preview.html",
) -> dict[str, Any]:
    """构建并写出封面风格盲选台 HTML 文件。"""
    out_dir = Path(target_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    deck_title: str | None = None
    deck_subtitle: str | None = None
    deck_points: list[str] | None = None
    if not title:
        deck_title, deck_subtitle, deck_points = _load_deck_defaults(out_dir)

    final_title = (title or deck_title or "YF-PPT 演示文稿封面").strip()
    final_subtitle = (subtitle if subtitle is not None else (deck_subtitle or "")).strip()
    final_points = points if points is not None else deck_points

    html_text = render_style_preview_html(
        final_title,
        final_subtitle,
        final_points,
        eyebrow=eyebrow,
    )
    out_path = out_dir / out_name
    out_path.write_text(html_text, encoding="utf-8")
    return {
        "ok": True,
        "path": str(out_path),
        "styles": [p["id"] for p in STYLE_PRESETS],
        "title": final_title,
    }


def _parse_cli_points(raw: str | None) -> list[str] | None:
    """将竖线分隔的要点字符串拆分为列表。"""
    if raw is None:
        return None
    items = [part.strip() for part in raw.split("|") if part.strip()]
    return items or None


def main(argv: list[str] | None = None) -> int:
    """命令行入口。"""
    parser = argparse.ArgumentParser(
        prog="style_preview.py",
        description="生成 yf-ppt v4.1.0 离线封面风格盲选台 HTML",
    )
    parser.add_argument("target_dir", help="输出目录（若存在 yf-deck.json 将自动读取标题）")
    parser.add_argument("--title", default=None, help="封面主标题")
    parser.add_argument("--subtitle", default=None, help="封面副标题")
    parser.add_argument("--points", default=None, help="竖线分隔的封面要点，例如 '要点A|要点B|要点C'")
    parser.add_argument("--eyebrow", default="", help="封面眉标文案")
    parser.add_argument("--out-name", default="style-preview.html", help="输出文件名")
    parser.add_argument("--compact", action="store_true", help="以紧凑单行 JSON 输出结果")
    args = parser.parse_args(argv)

    try:
        result = build_style_preview(
            args.target_dir,
            title=args.title,
            subtitle=args.subtitle,
            points=_parse_cli_points(args.points),
            eyebrow=args.eyebrow,
            out_name=args.out_name,
        )
    except Exception as exc:
        err = {"ok": False, "error": str(exc)}
        print(json.dumps(err, ensure_ascii=False), file=sys.stderr)
        return 1

    if args.compact:
        print(json.dumps(result, ensure_ascii=False, separators=(",", ":")))
    else:
        print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
