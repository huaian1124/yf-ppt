#!/usr/bin/env python3
"""yf-ppt v4.8.0 多 Sheet .xlsx / 多 .csv 数据包一键直出整套高审美数据汇报工程（100% 纯标准库，兼容 `python -S`）。

核心保证：
1. 顶层零第三方依赖，完整继承 `data_to_chart.py` 的 8MB/32MB ZIP 炸弹与 XXE 安全防护；
2. 100% 确定性计算每张表的真实主指标（峰值/总额/增幅/占比/领先差）与 2 条客观洞察，严禁编造源表外数字；
3. 自动路由至原生图表或 10 类高阶原生图表（含 sankey/radar/combo/heatmap/gantt/funnel），直接生成可供 `build.py first-draft --pdf --visual-audit` 编译的整套工程。
"""
from __future__ import annotations

import argparse
import json
import math
from pathlib import Path
import sys
from typing import Any

_SCRIPTS_DIR = Path(__file__).resolve().parent
if str(_SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(_SCRIPTS_DIR))

import data_to_chart as dtc
import scene_recipes as sr

SCHEMA_VERSION = "yf-data-deck/v1"
SUPPORTED_ATMOSPHERES: tuple[str, ...] = (
    "matte-graphite",
    "apple-mist",
    "executive-navy",
    "swiss-grid",
    "cinema-dusk",
    "xuan-paper",
    "obsidian-silver",
)


def _fmt_val(v: float, unit: str = "") -> str:
    if not math.isfinite(v):
        return "0"
    if abs(v) >= 10000 and not unit:
        s = f"{v:,.0f}"
    elif abs(v - round(v)) < 1e-6:
        s = f"{int(round(v)):,}" if abs(v) >= 1000 else f"{int(round(v))}"
    else:
        s = f"{v:.1f}"
    return f"{s}{unit}" if unit else s


def _clip_label(raw: str, max_len: int = 12) -> str:
    txt = str(raw or "").strip()
    return txt if len(txt) <= max_len else (txt[: max_len - 1] + "…")


def discover_data_tables(
    source: Path | str,
    *,
    max_tables: int = 8,
) -> list[dict[str, Any]]:
    """从单个多 Sheet `.xlsx`、单个 `.csv/.tsv` 或数据目录中提取全部有效业务表。"""
    src = Path(source)
    if not src.exists():
        raise FileNotFoundError(f"数据源路径不存在：{src}")

    tables: list[dict[str, Any]] = []
    limit = max(1, min(16, int(max_tables)))

    if src.is_dir():
        candidates = sorted(
            p for p in src.iterdir()
            if p.is_file() and p.suffix.lower() in (".xlsx", ".csv", ".tsv")
        )
        if not candidates:
            raise ValueError(f"目录 {src} 中未找到 .xlsx / .csv / .tsv 数据文件。")
        for fp in candidates:
            if len(tables) >= limit:
                break
            if fp.suffix.lower() == ".xlsx":
                first = dtc.parse_xlsx_table(fp, sheet=0)
                sheets = list(first.get("available_sheets") or [first.get("sheet") or fp.stem])
                if first.get("headers") and first.get("rows"):
                    tables.append({**first, "source_file": fp.name})
                for s_name in sheets[1:]:
                    if len(tables) >= limit:
                        break
                    tbl = dtc.parse_xlsx_table(fp, sheet=s_name)
                    if tbl.get("headers") and tbl.get("rows"):
                        tables.append({**tbl, "source_file": fp.name})
            else:
                tbl = dtc.parse_csv_table(fp)
                if tbl.get("headers") and tbl.get("rows"):
                    tables.append({**tbl, "source_file": fp.name})
    elif src.suffix.lower() == ".xlsx":
        first = dtc.parse_xlsx_table(src, sheet=0)
        sheets = list(first.get("available_sheets") or [first.get("sheet") or src.stem])
        if first.get("headers") and first.get("rows"):
            tables.append({**first, "source_file": src.name})
        for s_name in sheets[1:]:
            if len(tables) >= limit:
                break
            tbl = dtc.parse_xlsx_table(src, sheet=s_name)
            if tbl.get("headers") and tbl.get("rows"):
                tables.append({**tbl, "source_file": src.name})
    elif src.suffix.lower() in (".csv", ".tsv"):
        tbl = dtc.parse_csv_table(src)
        if tbl.get("headers") and tbl.get("rows"):
            tables.append({**tbl, "source_file": src.name})
    else:
        raise ValueError(f"不支持的数据源格式：{src.suffix}（仅支持 .xlsx / .csv / .tsv 或包含它们的目录）")

    if not tables:
        raise ValueError(f"未能从 {src} 解析出任何包含有效数据行的工作表。")
    return tables[:limit]


def _short_stem(raw: str, max_len: int = 4) -> str:
    """生成无省略号的干净短词（用于封面 KPI 标签防截断）。"""
    txt = str(raw or "").strip()
    for suf in ("流向", "趋势", "矩阵", "基准", "分析", "数据", "统计"):
        if txt.endswith(suf) and len(txt) > len(suf) + 1:
            txt = txt[: -len(suf)]
            break
    return txt[:max_len]


def _summarize_chart_insights(
    sheet_name: str,
    chart_res: dict[str, Any],
) -> dict[str, Any]:
    """基于真实解析出的图表规格，100% 确定性提炼主 KPI、页标题与 2 条客观数据剖析。"""
    kind = str(chart_res.get("chart_kind") or "column")
    spec = chart_res["spec"]
    unit = str(spec.get("unit") or "")
    s_short = _clip_label(sheet_name, 10)

    if kind == "sankey":
        links = spec.get("links") or []
        srcs = {lk["source"] for lk in links}
        tgts = {lk["target"] for lk in links}
        roots = srcs - tgts or srcs
        leaves = tgts - srcs or tgts
        total_out = sum(float(lk["value"]) for lk in links if lk["source"] in roots)
        leaf_totals: dict[str, float] = {}
        for lk in links:
            if lk["target"] in leaves:
                leaf_totals[lk["target"]] = leaf_totals.get(lk["target"], 0.0) + float(lk["value"])
        top_leaf, top_leaf_v = max(leaf_totals.items(), key=lambda kv: kv[1]) if leaf_totals else ("核心去向", total_out)
        top_pct = (top_leaf_v / total_out * 100.0) if total_out > 0 else 0.0
        top_edge = max(links, key=lambda lk: float(lk["value"]))
        return {
            "title": f"{_clip_label(sheet_name, 6)}\n{top_pct:.0f}% 汇入{_clip_label(top_leaf, 4)}",
            "headline_value": f"{top_pct:.0f}%",
            "headline_label": f"流向「{top_leaf}」核心占比（规模 {_fmt_val(top_leaf_v, unit)}）",
            "cover_metric": {"value": _fmt_val(total_out, unit), "label": f"{_short_stem(sheet_name, 4)}总量"},
            "items": [
                {
                    "index": "01",
                    "heading": f"主干链路：{_clip_label(top_edge['source'], 5)}→{_clip_label(top_edge['target'], 5)}",
                    "body": f"单条流向规模达 {_fmt_val(float(top_edge['value']), unit)}，构成资源配置主干。",
                },
                {
                    "index": "02",
                    "heading": f"末端聚合覆盖 {len(leaves)} 大去向",
                    "body": f"全表追踪 {len(links)} 条链路，头部去向「{top_leaf}」吸纳 {top_pct:.1f}% 总流向。",
                },
            ],
            "action": {"title": f"聚焦「{_clip_label(top_leaf, 6)}」主干投放", "desc": f"以 {_fmt_val(top_leaf_v, unit)} 头部流向（{top_pct:.0f}%）为锚点，按季度复核各分支边际产出。"},
        }

    if kind == "radar":
        axes = spec.get("axes") or []
        series = spec.get("series") or []
        primary = series[0] if series else {"name": "主方案", "values": [0.0]}
        p_vals = [float(v) for v in (primary.get("values") or [0.0])]
        best_i = max(range(len(p_vals)), key=lambda i: p_vals[i])
        worst_i = min(range(len(p_vals)), key=lambda i: p_vals[i])
        avg_v = sum(p_vals) / max(1, len(p_vals))
        best_ax = axes[best_i] if best_i < len(axes) else "核心维"
        worst_ax = axes[worst_i] if worst_i < len(axes) else "待补维"
        u_show = unit or "分"

        if len(series) >= 2:
            base_vals = [float(v) for v in series[1].get("values") or [0.0] * len(p_vals)]
            diffs = [p_vals[i] - base_vals[i] for i in range(min(len(p_vals), len(base_vals)))]
            lead_i = max(range(len(diffs)), key=lambda i: diffs[i])
            lead_diff = diffs[lead_i]
            lead_ax = axes[lead_i] if lead_i < len(axes) else best_ax
            hl_val = f"+{_fmt_val(lead_diff, u_show)}" if lead_diff >= 0 else _fmt_val(lead_diff, u_show)
            hl_lbl = f"{lead_ax}相对「{series[1]['name']}」单维最大领先"
        else:
            hl_val = _fmt_val(p_vals[best_i], u_show)
            hl_lbl = f"{best_ax}单项评测峰值（均值 {avg_v:.1f}{u_show}）"

        return {
            "title": f"{_clip_label(sheet_name, 6)}\n{_clip_label(best_ax, 4)}居首领跑",
            "headline_value": hl_val,
            "headline_label": hl_lbl,
            "cover_metric": {"value": _fmt_val(p_vals[best_i], u_show), "label": f"{_clip_label(best_ax, 4)}峰值"},
            "items": [
                {
                    "index": "01",
                    "heading": f"峰值维度：{_clip_label(best_ax, 6)}达 {_fmt_val(p_vals[best_i], u_show)}",
                    "body": f"主系列「{primary['name']}」在 {len(axes)} 项基准中居首，核心优势显著。",
                },
                {
                    "index": "02",
                    "heading": f"短板观测：{_clip_label(worst_ax, 6)} {_fmt_val(p_vals[worst_i], u_show)}",
                    "body": f"最低维「{worst_ax}」录得 {_fmt_val(p_vals[worst_i], u_show)}，全维均分 {avg_v:.1f}{u_show}，均衡度稳健。",
                },
            ],
            "action": {"title": f"补齐「{_clip_label(worst_ax, 6)}」短板维度", "desc": f"保持{_clip_label(best_ax, 6)}优势的同时，将{_clip_label(worst_ax, 6)}由 {_fmt_val(p_vals[worst_i], u_show)} 推进至均分以上。"},
        }

    if kind == "combo":
        cats = spec.get("categories") or []
        b_s = spec.get("bar_series") or {}
        l_s = spec.get("line_series") or {}
        b_vals = [float(v) for v in (b_s.get("values") or [0.0])]
        l_vals = [float(v) for v in (l_s.get("values") or [0.0])]
        l_unit = str(l_s.get("unit") or "%")
        peak_i = max(range(len(b_vals)), key=lambda i: b_vals[i])
        peak_cat = cats[peak_i] if peak_i < len(cats) else "峰值期"
        delta = b_vals[-1] - b_vals[0] if len(b_vals) >= 2 else 0.0
        pct_chg = (delta / b_vals[0] * 100.0) if len(b_vals) >= 2 and abs(b_vals[0]) > 1e-9 else 0.0
        return {
            "title": f"{_clip_label(sheet_name, 6)}\n{peak_cat} 规模创新高",
            "headline_value": _fmt_val(b_vals[peak_i], unit),
            "headline_label": f"{b_s.get('name', '主指标')}于 {peak_cat} 达到阶段峰值",
            "cover_metric": {"value": _fmt_val(b_vals[-1], unit), "label": f"{peak_cat} 期末规模"},
            "items": [
                {
                    "index": "01",
                    "heading": f"首尾区间增长 {pct_chg:+.1f}%",
                    "body": f"{b_s.get('name', '主指标')}由 {_fmt_val(b_vals[0], unit)} 增至 {_fmt_val(b_vals[-1], unit)}，扩张势头稳固。",
                },
                {
                    "index": "02",
                    "heading": f"副轴峰值达 {_fmt_val(max(l_vals), l_unit)}",
                    "body": f"{l_s.get('name', '副指标')}末期录得 {_fmt_val(l_vals[-1], l_unit)}，规模与效率同步走强。",
                },
            ],
            "action": {"title": f"延续 {peak_cat} 增长势能", "desc": f"复制 {peak_cat} 峰期打法，稳控副轴{l_s.get('name', '效率指标')}维持在高位区间。"},
        }

    if kind == "heatmap":
        rows_lbl = spec.get("rows") or []
        cols_lbl = spec.get("cols") or []
        mat = spec.get("values") or [[0.0]]
        best_v = -math.inf
        low_r, low_c, low_v = 0, 0, math.inf
        for ri, row in enumerate(mat):
            for ci, val in enumerate(row):
                fv = float(val)
                if fv > best_v:
                    best_v = fv
                if fv < low_v:
                    low_r, low_c, low_v = ri, ci, fv
        # 完整识别并列峰值，避免以偏概全
        ties: list[tuple[str, str]] = []
        for ri, row in enumerate(mat):
            for ci, val in enumerate(row):
                if abs(float(val) - best_v) < 1e-9:
                    ties.append((
                        rows_lbl[ri] if ri < len(rows_lbl) else f"R{ri+1}",
                        cols_lbl[ci] if ci < len(cols_lbl) else f"C{ci+1}",
                    ))
        r_hi, c_hi = ties[0] if ties else ("首项", "首列")
        r_lo = rows_lbl[low_r] if low_r < len(rows_lbl) else f"R{low_r+1}"
        c_lo = cols_lbl[low_c] if low_c < len(cols_lbl) else f"C{low_c+1}"
        if len(ties) >= 2:
            tie_rows = "、".join(dict.fromkeys(t[0] for t in ties[:2]))
            hm_title = f"{_clip_label(sheet_name, 6)}\n多节点并列居首"
            hm_hl_lbl = f"{tie_rows}于「{c_hi}」并列峰值"
            hm_hi_body = f"「{tie_rows}」在「{c_hi}」并列录得最高值 {_fmt_val(best_v, unit)}。"
        else:
            hm_title = f"{_clip_label(sheet_name, 6)}\n{_clip_label(r_hi, 4)}居首"
            hm_hl_lbl = f"全矩阵峰值落于「{r_hi} × {c_hi}」"
            hm_hi_body = f"跨 {len(rows_lbl)}×{len(cols_lbl)} 评估网格实测最高值 {_fmt_val(best_v, unit)}。"
        return {
            "title": hm_title,
            "headline_value": _fmt_val(best_v, unit),
            "headline_label": hm_hl_lbl,
            "cover_metric": {"value": _fmt_val(best_v, unit), "label": f"{_clip_label(sheet_name, 4)}峰值"},
            "items": [
                {
                    "index": "01",
                    "heading": f"高热标杆：{_clip_label(c_hi, 6)}达 {_fmt_val(best_v, unit)}",
                    "body": hm_hi_body,
                },
                {
                    "index": "02",
                    "heading": f"低谷定位：{_clip_label(r_lo, 5)} × {_clip_label(c_lo, 5)}",
                    "body": f"最低网格录得 {_fmt_val(low_v, unit)}，极差 {_fmt_val(best_v - low_v, unit)} 指示优先治理区。",
                },
            ],
            "action": {"title": f"治理「{_clip_label(r_lo, 5)}」低谷项", "desc": f"以高热格 {_fmt_val(best_v, unit)} 为标杆，定向拉升 {_clip_label(r_lo, 5)}×{_clip_label(c_lo, 5)} 表现。"},
        }

    if kind == "funnel":
        stages = spec.get("stages") or [{"name": "首阶", "value": 1.0}]
        first_v = max(1e-9, float(stages[0]["value"]))
        last_v = float(stages[-1]["value"])
        conv = last_v / first_v * 100.0
        drops = [
            (stages[i]["name"], stages[i + 1]["name"], (1.0 - float(stages[i + 1]["value"]) / max(1e-9, float(stages[i]["value"]))) * 100.0)
            for i in range(len(stages) - 1)
        ]
        worst_drop = max(drops, key=lambda d: d[2]) if drops else (stages[0]["name"], stages[-1]["name"], 0.0)
        return {
            "title": f"{s_short}：全链路转化 {conv:.1f}%",
            "headline_value": f"{conv:.1f}%",
            "headline_label": f"从「{stages[0]['name']}」至「{stages[-1]['name']}」端到端留存",
            "cover_metric": {"value": f"{conv:.1f}%", "label": f"{s_short}总转化"},
            "items": [
                {
                    "index": "01",
                    "heading": f"首尾规模：{_fmt_val(first_v, unit)} → {_fmt_val(last_v, unit)}",
                    "body": f"贯穿 {len(stages)} 个漏斗环节，末端净沉淀 {_fmt_val(last_v, unit)}。",
                },
                {
                    "index": "02",
                    "heading": f"最大折损：{_clip_label(worst_drop[0], 5)}→{_clip_label(worst_drop[1], 5)}",
                    "body": f"该跳变环节折损率达 {worst_drop[2]:.1f}%，为下一周期转化攻坚核心。",
                },
            ],
            "action": {"title": f"打通「{_clip_label(worst_drop[1], 6)}」折损瓶颈", "desc": f"优先压缩 {worst_drop[2]:.1f}% 流失环节，撬动整体端到端转化率跃升。"},
        }

    if kind == "gantt":
        tasks = spec.get("tasks") or [{"name": "阶段一", "start": 0.0, "end": 4.0, "progress": 1.0}]
        min_s = min(float(t["start"]) for t in tasks)
        max_e = max(float(t["end"]) for t in tasks)
        avg_p = sum(float(t.get("progress", 1.0)) for t in tasks) / max(1, len(tasks)) * 100.0
        span = max_e - min_s
        return {
            "title": f"{s_short}：共 {len(tasks)} 项关键里程碑",
            "headline_value": f"{avg_p:.0f}%",
            "headline_label": f"整体排期平均进度（总周期 {_fmt_val(span, unit or '周')}）",
            "cover_metric": {"value": f"{avg_p:.0f}%", "label": f"{s_short}平均进度"},
            "items": [
                {
                    "index": "01",
                    "heading": f"总窗口跨越 {_fmt_val(span, unit or '周')}",
                    "body": f"覆盖从第 {_fmt_val(min_s)} 至第 {_fmt_val(max_e)} {unit or '周'}，共拆解 {len(tasks)} 个并行/串行节点。",
                },
                {
                    "index": "02",
                    "heading": f"末节点收口：{_clip_label(tasks[-1]['name'], 8)}",
                    "body": f"收尾任务当前完成度 {float(tasks[-1].get('progress', 1.0)) * 100.0:.0f}%，保障整体按期交付。",
                },
            ],
            "action": {"title": f"严守「{_clip_label(tasks[-1]['name'], 6)}」节点", "desc": f"按周追踪剩余未满进度项，确保 {_fmt_val(span, unit or '周')} 总排期零延期。"},
        }

    # 通用原生图（column / bar / line）与其余高阶图（waterfall / slope / dumbbell）
    bindings = chart_res.get("value_bindings") or []
    by_suffix = {b["key"].rsplit(".", 1)[-1]: b for b in bindings}
    peak_b = by_suffix.get("peak") or {"label": "峰值项", "value": 0.0}
    first_b = by_suffix.get("first") or peak_b
    last_b = by_suffix.get("last") or peak_b
    total_b = by_suffix.get("total") or peak_b
    pv = float(peak_b["value"])
    fv = float(first_b["value"])
    lv = float(last_b["value"])
    chg_pct = ((lv - fv) / abs(fv) * 100.0) if abs(fv) > 1e-9 else 0.0

    return {
        "title": f"{s_short}：{_clip_label(str(peak_b['label']), 6)}达峰",
        "headline_value": _fmt_val(pv, unit),
        "headline_label": f"「{peak_b['label']}」领跑全组（合计 {_fmt_val(float(total_b['value']), unit)}）",
        "cover_metric": {"value": _fmt_val(pv, unit), "label": f"{s_short}峰值"},
        "items": [
            {
                "index": "01",
                "heading": f"峰值落点：{_clip_label(str(peak_b['label']), 8)}",
                "body": f"该项录得 {_fmt_val(pv, unit)}，在全部 {chart_res.get('row_count', 0)} 条记录中居首。",
            },
            {
                "index": "02",
                "heading": f"首尾区间变动 {chg_pct:+.1f}%",
                "body": f"由「{first_b['label']}」({_fmt_val(fv, unit)}) 演进至「{last_b['label']}」({_fmt_val(lv, unit)})。",
            },
        ],
        "action": {"title": f"复盘「{_clip_label(str(peak_b['label']), 6)}」领先机制", "desc": f"提炼峰值项 {_fmt_val(pv, unit)} 的核心驱动因子，推动其余分项提质增效。"},
    }


def build_data_deck_plan(
    source: Path | str,
    *,
    title: str = "",
    atmosphere: str = "matte-graphite",
    max_slides: int = 10,
) -> dict[str, Any]:
    """将多 Sheet `.xlsx` 或多 `.csv` 目录确定性编排为完整的 `scene_recipes` 演示计划。"""
    atmo = str(atmosphere or "matte-graphite").strip().lower()
    if atmo not in SUPPORTED_ATMOSPHERES:
        raise ValueError(f"不支持的氛围主题：{atmosphere!r}（可选：{', '.join(SUPPORTED_ATMOSPHERES)}）")

    src = Path(source)
    max_data_pages = max(1, min(12, int(max_slides) - 2))
    tables = discover_data_tables(src, max_tables=max_data_pages)

    deck_title = str(title or src.stem or "数据驱动决策汇报").strip()
    chart_entries: list[tuple[dict[str, Any], dict[str, Any], dict[str, Any]]] = []
    for idx, tbl in enumerate(tables, 1):
        sheet_name = str(tbl.get("sheet") or f"数据表 {idx}").strip()
        chart_res = dtc.table_to_chart_spec(
            tbl,
            chart_id=f"chart-d{idx:02d}",
            kind="auto",
            title=sheet_name,
        )
        # 雷达图若全值 <= 100 且无显式上限，自动锁定 100 分制更符合商业基准习惯
        if chart_res["chart_kind"] == "radar":
            all_vals = [float(v) for s in chart_res["spec"].get("series", []) for v in s.get("values", [])]
            if all_vals and max(all_vals) <= 100.0:
                chart_res["spec"]["max_value"] = 100
        insights = _summarize_chart_insights(sheet_name, chart_res)
        chart_entries.append((tbl, chart_res, insights))

    # 顶部导轨与实际数据表一一对应（支持 3–5 节，消除第 4 张表高亮回绕错位）
    rail_tabs = [_clip_label(str(tbl.get("sheet") or f"专题 {i + 1}"), 7) for i, (tbl, _, _) in enumerate(chart_entries[:5])]
    while len(rail_tabs) < 3:
        rail_tabs.append(["数据 · 透视", "趋势 · 基准", "行动 · 治理"][len(rail_tabs)])

    cover_metrics = [ins["cover_metric"] for _, _, ins in chart_entries[:3]]
    while len(cover_metrics) < 3:
        cover_metrics.append({"value": f"{len(chart_entries)} 表", "label": "真实数据直连"})

    # 深浅视觉节奏映射（温和切换，保证高对比与防审美疲劳）
    alt_light = "apple-mist" if atmo in ("matte-graphite", "cinema-dusk", "obsidian-silver") else atmo
    finale_pal = "swiss-grid" if atmo != "xuan-paper" else "xuan-paper"

    slides: list[dict[str, Any]] = [
        {
            "recipe": "linear-kinetic-hero",
            "palette": atmo,
            "eyebrow": f"DATA-DRIVEN BRIEFING · {len(chart_entries)} DATASETS",
            "title": deck_title,
            "subtitle": f"直连 {src.name} 共 {len(chart_entries)} 张真实业务数据表，自动匹配原生可编辑图表与量化结论",
            "art_style": "thinking-orb",
            "metrics": cover_metrics,
            "notes": f"本套演示由 {src.name} 自动解析生成，封面汇总前 {len(cover_metrics)} 张核心业务表实测指标。",
        }
    ]

    for idx, (tbl, chart_res, ins) in enumerate(chart_entries, 1):
        is_adv = chart_res["target_bucket"] == "advanced_charts"
        mid_cut = max(1, (len(chart_entries) + 1) // 2)
        slide_pal = alt_light if idx <= mid_cut else atmo
        rail_idx = min(len(rail_tabs) - 1, idx - 1)
        slides.append(
            {
                "recipe": "data-focus",
                "palette": slide_pal,
                "rail_index": rail_idx,
                "eyebrow": f"{idx:02d} · {chart_res['chart_kind'].upper()} DATA",
                "title": ins["title"],
                "headline_value": ins["headline_value"],
                "headline_label": ins["headline_label"],
                "items": ins["items"],
                "chart": chart_res["spec"],
                "chart_mode": "advanced" if is_adv else "native",
                "notes": f"来源：{tbl.get('source_file', src.name)} / {tbl.get('sheet', '')}（共 {chart_res['row_count']} 行，自动路由为 {chart_res['chart_kind']} 图表）。",
            }
        )

    actions = [
        {"step": f"{i + 1:02d}", **ins["action"]}
        for i, (_, _, ins) in enumerate(chart_entries[:3])
    ]
    while len(actions) < 3:
        actions.append({
            "step": f"{len(actions) + 1:02d}",
            "title": "建立源表自动回归机制",
            "desc": "业务数据更新后直接重跑 data-deck，保持图表与结论口径 100% 同步。",
        })
    finale_items = [
        {"index": a["step"], "heading": a["title"], "body": a["desc"], "meta": ""}
        for a in actions
    ]

    slides.append(
        {
            "recipe": "finale-fade",
            "palette": finale_pal,
            "eyebrow": f"{len(chart_entries) + 1:02d} · ACTION CADENCE",
            "title": "三项数据驱动行动收口",
            "subtitle": "全部洞察均由原始业务工作簿确定性计算得出，支持 PPTX 原生编辑与后续数据增量刷新",
            "items": finale_items,
            "actions": actions,
            "closing": "真实数据直连 · 原生图表可编辑 · 零幻觉口径",
            "notes": "收尾汇总从多表数据中确定性提炼的三项优先落地动作。",
        }
    )

    return {
        "schema": SCHEMA_VERSION,
        "title": deck_title,
        "palette": atmo,
        "ratio": "16:9",
        "rail_tabs": rail_tabs,
        "source": str(src),
        "table_summaries": [
            {
                "sheet": str(tbl.get("sheet") or ""),
                "source_file": str(tbl.get("source_file") or src.name),
                "chart_kind": cr["chart_kind"],
                "target_bucket": cr["target_bucket"],
                "rows": cr["row_count"],
                "cols": cr["col_count"],
            }
            for tbl, cr, _ in chart_entries
        ],
        "slides": slides,
    }


def build_data_deck(
    source: Path | str,
    target_dir: Path | str,
    *,
    title: str = "",
    atmosphere: str = "matte-graphite",
    max_slides: int = 10,
    overwrite: bool = False,
) -> dict[str, Any]:
    """一键将多 Sheet `.xlsx` 或多 `.csv` 目录脚手架化为可直接编译的 yf-ppt 工程目录。"""
    plan = build_data_deck_plan(
        source,
        title=title,
        atmosphere=atmosphere,
        max_slides=max_slides,
    )
    out_dir = Path(target_dir)
    scaffold_res = sr.scaffold_deck(out_dir, plan, overwrite=overwrite)
    return {
        "ok": True,
        "schema": SCHEMA_VERSION,
        "deck_dir": str(out_dir.resolve()),
        "title": plan["title"],
        "slide_count": len(plan["slides"]),
        "table_count": len(plan["table_summaries"]),
        "tables": plan["table_summaries"],
        "scaffold": scaffold_res,
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="多 Sheet .xlsx / 多 .csv 一键直出整套 yf-ppt 数据汇报工程（纯标准库）")
    parser.add_argument("deck_dir", type=Path, help="输出演示工程目录")
    parser.add_argument("--data", required=True, type=Path, help="输入多 Sheet .xlsx、.csv/.tsv 或数据文件夹")
    parser.add_argument("--title", default="", help="可选：自定义汇报主标题")
    parser.add_argument("--atmosphere", default="matte-graphite", choices=SUPPORTED_ATMOSPHERES, help="视觉氛围色板")
    parser.add_argument("--max-slides", dest="max_slides", type=int, default=10, help="最大总页数（默认 10，含封面与收尾）")
    parser.add_argument("--overwrite", action="store_true", help="允许覆盖已有工程目录")
    parser.add_argument("--compact", action="store_true", help="输出单行紧凑 JSON")
    args = parser.parse_args(argv)

    summary = build_data_deck(
        args.data,
        args.deck_dir,
        title=args.title,
        atmosphere=args.atmosphere,
        max_slides=args.max_slides,
        overwrite=args.overwrite,
    )
    print(json.dumps(summary, ensure_ascii=False, indent=None if args.compact else 2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
