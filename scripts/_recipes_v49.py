"""yf-ppt v4.9.0 五百强高管汇报 × 旗舰发布会 Bento × 国赛金奖版式配方子模块（100% 纯标准库，兼容 python -S）。

新增 3 套高辨识视觉配方：
- flagship-bento-grid：苹果/华为发布会级非对称 Bento Grid 总览页（1 大核心主格 + 4–5 组差异比例硬核数字/特性格）
- mbb-executive-grid：世界五百强 / 麦肯锡结论先行高管汇报页（Action Title + RAG 证据卡/原生图解双栏 + Source 出处行）
- harvey-matrix-compare：五百强供应商评审 & 互联网+/挑战杯国赛金奖哈维球竞品“降维打击”矩阵页
"""
from __future__ import annotations

from typing import Any

V49_RECIPE_CATALOG: dict[str, dict[str, Any]] = {
    "flagship-bento-grid": {
        "name": "flagship-bento-grid",
        "role": "bento_showcase",
        "default_palette": "matte-graphite",
        "morph_anchors": ["stage-canvas", "accent-rule"],
        "description": "苹果/华为发布会级非对称 Bento Grid 总览页：1 大核心卖点主格 + 4–5 组非对称硬核指标/特性格，1px 精细描边与严格呼吸槽",
        "requires_image": False,
    },
    "mbb-executive-grid": {
        "name": "mbb-executive-grid",
        "role": "executive_boardroom",
        "default_palette": "executive-navy",
        "morph_anchors": ["stage-canvas", "accent-rule"],
        "description": "世界五百强/MBB 结论先行高管汇报页：整句 Action Title + 2–3 栏 RAG 证据卡或图解双栏剖析 + 强制左下角 Source 出处行",
        "requires_image": False,
    },
    "harvey-matrix-compare": {
        "name": "harvey-matrix-compare",
        "role": "competition_matrix",
        "default_palette": "executive-navy",
        "morph_anchors": ["stage-canvas", "accent-rule"],
        "description": "五百强评审 & 国赛金奖哈维球竞品矩阵页：Action Title + 100% 矢量可编辑 Harvey Balls 评估表（高亮我方列）+ 护城河结论条 + Source",
        "requires_image": False,
    },
}


def _rag_colors(status: str, is_dark: bool) -> tuple[str, str, str]:
    """返回 WCAG 达标的 RAG 语义胶囊颜色 (bg, fg, default_label)。"""
    key = str(status or "").strip().lower()
    if key in ("lead", "ahead", "best", "领先"):
        return ("#163B2B", "#86EFAC", "领先") if is_dark else ("#DCFCE7", "#14532D", "领先")
    if key in ("ok", "green", "on_track", "达标", "正常"):
        return ("#17384A", "#93C5FD", "达标") if is_dark else ("#E0F2FE", "#0C4A6E", "达标")
    if key in ("warn", "amber", "watch", "关注", "预警"):
        return ("#453214", "#FCD34D", "关注") if is_dark else ("#FEF3C7", "#78350F", "关注")
    if key in ("risk", "red", "block", "风险", "滞后"):
        return ("#4A1C20", "#FCA5A5", "风险") if is_dark else ("#FEE2E2", "#7F1D1D", "风险")
    return ("#262B36", "#D4DAE3", key.upper() or "重点") if is_dark else ("#E8EEF6", "#0F1F38", key or "重点")


def build_v49_renderers(h: dict[str, Any]) -> dict[str, Any]:
    """注入 scene_recipes 共享原语，构造 3 套 v4.9.0 标志性配方的纯函数渲染器。"""
    _esc = h["_esc"]
    _esc_attr = h["_esc_attr"]
    _estimate_title_lines = h["_estimate_title_lines"]
    _normalize_items = h["_normalize_items"]
    _render_footer = h["_render_footer"]
    FONT_DISPLAY = h["FONT_DISPLAY"]
    FONT_NUM = h["FONT_NUM"]
    FONT_SANS = h["FONT_SANS"]

    def _render_source_footer(
        palette: dict[str, Any],
        source_text: str,
        page: int,
        total: int,
    ) -> str:
        """五百强标准底栏：左对齐 Source 出处（>=22px 高对比），右对齐清晰页码。"""
        src = str(source_text or "").strip()
        if src and not (src.lower().startswith("source") or src.startswith("来源") or src.startswith("数据来源")):
            src = f"Source: {src}"
        if not src:
            src = "Source: 内部经营台账与公开财报口径核验"
        return (
            f'<div style="position:absolute;left:100px;top:986px;width:1720px;height:46px;'
            f'border-top:1px solid {palette["hairline"]};padding-top:12px;box-sizing:border-box;">'
            f'<div style="position:absolute;left:0px;top:12px;width:1480px;'
            f'font-family:{FONT_SANS};font-size:22px;line-height:1.25;color:{palette["text_muted"]};'
            f'white-space:nowrap;overflow:hidden;text-overflow:ellipsis;">{_esc(src)}</div>'
            f'<div style="position:absolute;right:0px;top:12px;width:200px;text-align:right;'
            f'font-family:{FONT_NUM};font-size:22px;font-weight:700;letter-spacing:0.08em;'
            f'color:{palette["text_secondary"]};">{page:02d} / {total:02d}</div>'
            f"</div>"
        )

    def _render_flagship_bento_grid(
        spec: dict[str, Any],
        palette: dict[str, Any],
        page: int,
        total: int,
        deck_meta: dict[str, Any],
    ) -> tuple[str, list[str]]:
        """苹果 / 华为发布会级非对称 Bento Grid 总览页。"""
        title = str(spec.get("title") or deck_meta.get("title") or "下一代旗舰架构全维跃升")
        eyebrow = str(spec.get("eyebrow") or deck_meta.get("eyebrow") or "FLAGSHIP ARCHITECTURE · BENTO OVERVIEW")
        badge = str(spec.get("badge") or spec.get("subtitle") or "")
        footer_text = str(spec.get("footer") or deck_meta.get("footer") or deck_meta.get("title") or "旗舰架构总览")
        source_text = str(spec.get("source") or "")

        # 顶部精简眉题（>=28px 满足 14pt 正文底线）+ 大标题 + 进度感知 Morph 装饰条 + 可选右侧摘要徽标
        eyebrow_el = (
            f'<div style="position:absolute;left:100px;top:40px;width:1180px;'
            f'font-family:{FONT_SANS};font-size:28px;font-weight:700;letter-spacing:0.10em;'
            f'color:{palette["accent"]};">{_esc(eyebrow)}</div>'
        )
        t_lines = _estimate_title_lines(title, 50.0, 1240.0)
        t_size = 50 if t_lines <= 1 else 42
        title_el = (
            f'<h1 class="slide-title" style="position:absolute;left:100px;top:88px;width:1240px;margin:0;'
            f'font-family:{FONT_DISPLAY};font-size:{t_size}px;line-height:1.18;font-weight:700;'
            f'color:{palette["text"]};">{_esc(title)}</h1>'
        )
        prog_w = max(140, min(1720, round(1720 * (page / max(1, total)))))
        rule_bg = (
            f'<div style="position:absolute;left:100px;top:164px;width:1720px;height:2px;'
            f'background:{palette["hairline"]};"></div>'
        )
        rule_el = (
            f'<div data-morph-id="accent-rule" style="position:absolute;left:100px;top:163px;'
            f'width:{prog_w}px;height:4px;background:{palette["accent"]};border-radius:2px;"></div>'
        )
        badge_el = ""
        if badge:
            badge_el = (
                f'<div style="position:absolute;right:100px;top:86px;max-width:440px;'
                f'padding:10px 22px;border-radius:999px;background:{palette["surface"]};'
                f'border:1px solid {palette["hairline_strong"]};text-align:right;'
                f'font-family:{FONT_SANS};font-size:28px;font-weight:600;'
                f'color:{palette["text_secondary"]};white-space:nowrap;">{_esc(badge)}</div>'
            )

        # 解析主格（hero）与右侧 4–5 组非对称特性格（cells）
        hero_raw = spec.get("hero") if isinstance(spec.get("hero"), dict) else {}
        raw_cells = spec.get("cells") or spec.get("bento_cells") or spec.get("metrics") or []
        cells: list[dict[str, str]] = []
        if isinstance(raw_cells, list):
            for c in raw_cells:
                if isinstance(c, dict):
                    cells.append({
                        "kicker": str(c.get("kicker") or c.get("tag") or "").strip(),
                        "value": str(c.get("value") or c.get("metric") or c.get("num") or "").strip(),
                        "label": str(c.get("label") or c.get("title") or c.get("heading") or "").strip(),
                        "desc": str(c.get("desc") or c.get("body") or "").strip(),
                        "highlight": "1" if c.get("highlight") else "",
                    })
        if not hero_raw and cells:
            first = cells.pop(0)
            hero_raw = {
                "kicker": first["kicker"] or "CORE BREAKTHROUGH",
                "value": first["value"] or "3.4×",
                "title": first["label"] or "核心架构代际跨越",
                "body": first["desc"] or "以统一内存与原生矢量渲染重塑全链路能效与交互响应。",
            }
        while len(cells) < 4:
            idx = len(cells) + 1
            cells.append({
                "kicker": f"SPEC 0{idx}",
                "value": f"0{idx}",
                "label": f"关键能力维度 {idx}",
                "desc": "以精确结构化工程指标替代空泛修饰语。",
                "highlight": "",
            })

        hero_kicker = str(hero_raw.get("kicker") or hero_raw.get("tag") or "CORE ARCHITECTURE")
        hero_val = str(hero_raw.get("value") or hero_raw.get("metric") or "3.4×")
        hero_title = str(hero_raw.get("title") or hero_raw.get("heading") or "全域能效与延迟双突破")
        hero_body = str(hero_raw.get("body") or hero_raw.get("desc") or "重构底层计算与内存调度通道，在真实重载场景下维持持续峰值吞吐与冷静功耗。")
        sub_stats = hero_raw.get("sub_metrics") if isinstance(hero_raw.get("sub_metrics"), list) else []

        # 左侧主视觉锚点大格 (left=100, top=196, w=660, h=752)
        sub_stats_html = ""
        if sub_stats:
            s_items = [s for s in sub_stats if isinstance(s, dict)][:2]
            sw = (660 - 72) // max(1, len(s_items))
            cols_s: list[str] = []
            for si, st in enumerate(s_items):
                bl = f"border-left:1px solid {palette['hairline']};padding-left:22px;" if si > 0 else ""
                cols_s.append(
                    f'<div style="position:absolute;left:{si * sw}px;top:0px;width:{sw}px;height:112px;{bl}box-sizing:border-box;">'
                    f'<div style="font-family:{FONT_NUM};font-size:38px;font-weight:700;line-height:1.1;'
                    f'color:{palette["text"]};white-space:nowrap;">{_esc(st.get("value") or "")}</div>'
                    f'<div style="font-family:{FONT_SANS};font-size:28px;line-height:1.30;margin-top:6px;'
                    f'color:{palette["text_secondary"]};">{_esc(st.get("label") or "")}</div>'
                    f"</div>"
                )
            sub_stats_html = (
                f'<div style="position:absolute;left:36px;top:586px;width:588px;height:128px;'
                f'border-top:1px solid {palette["hairline"]};padding-top:18px;box-sizing:border-box;">'
                f'<div style="position:relative;width:588px;height:106px;">{"".join(cols_s)}</div></div>'
            )

        hero_val_size = 92 if len(hero_val) <= 6 else (76 if len(hero_val) <= 10 else 60)
        hero_cell = (
            f'<div style="position:absolute;left:100px;top:196px;width:660px;height:752px;'
            f'border-radius:20px;background:{palette["surface"]};border:1px solid {palette["hairline_strong"]};'
            f'box-sizing:border-box;overflow:hidden;">'
            f'<div style="position:absolute;left:0px;top:0px;width:660px;height:6px;background:{palette["accent"]};"></div>'
            f'<div style="position:absolute;left:36px;top:36px;width:588px;'
            f'font-family:{FONT_SANS};font-size:28px;font-weight:700;letter-spacing:0.08em;'
            f'color:{palette["accent"]};">{_esc(hero_kicker)}</div>'
            f'<div data-yf-fx="odometer" style="position:absolute;left:36px;top:96px;width:588px;'
            f'font-family:{FONT_NUM};font-size:{hero_val_size}px;line-height:1.04;font-weight:700;'
            f'color:{palette["text"]};white-space:nowrap;">{_esc(hero_val)}</div>'
            f'<div style="position:absolute;left:36px;top:224px;width:588px;'
            f'font-family:{FONT_DISPLAY};font-size:38px;line-height:1.28;font-weight:700;'
            f'color:{palette["text"]};">{_esc(hero_title)}</div>'
            f'<p style="position:absolute;left:36px;top:344px;width:588px;margin:0;'
            f'font-family:{FONT_SANS};font-size:28px;line-height:1.54;'
            f'color:{palette["text_secondary"]};">{_esc(hero_body)}</p>'
            f"{sub_stats_html}"
            f"</div>"
        )

        # 右侧非对称 Bento 单元格（支持 4 格 2+2 镜像非对称，或 5 格 2+3 经典苹果/华为 6 格总览）
        use_five = len(cells) >= 5
        rx0, ry0, gap = 782, 196, 22
        top_h = 365
        bot_y = ry0 + top_h + gap
        bot_h = 752 - top_h - gap

        if use_five:
            coords = [
                (rx0, ry0, 604, top_h),
                (rx0 + 604 + gap, ry0, 412, top_h),
                (rx0, bot_y, 331, bot_h),
                (rx0 + 331 + gap, bot_y, 331, bot_h),
                (rx0 + (331 + gap) * 2, bot_y, 332, bot_h),
            ]
            active_cells = cells[:5]
        else:
            coords = [
                (rx0, ry0, 604, top_h),
                (rx0 + 604 + gap, ry0, 412, top_h),
                (rx0, bot_y, 412, bot_h),
                (rx0 + 412 + gap, bot_y, 604, bot_h),
            ]
            active_cells = cells[:4]

        bento_nodes: list[str] = []
        for idx, (cell, (cx, cy, cw, ch)) in enumerate(zip(active_cells, coords)):
            is_hl = bool(cell["highlight"])
            bg_c = palette["surface_alt"] if (idx % 2 == 1 and not is_hl) else palette["surface"]
            border_c = palette["accent"] if is_hl else palette["hairline"]
            border_w = "2px" if is_hl else "1px"
            val_txt = cell["value"]
            is_narrow = cw <= 350
            v_size = 46 if (is_narrow and len(val_txt) >= 5) else (54 if is_narrow else (62 if len(val_txt) <= 7 else 50))
            kicker_txt = cell["kicker"] or f"0{idx + 1}"
            bento_nodes.append(
                f'<div style="position:absolute;left:{cx}px;top:{cy}px;width:{cw}px;height:{ch}px;'
                f'border-radius:18px;background:{bg_c};border:{border_w} solid {border_c};'
                f'padding:24px 26px;box-sizing:border-box;overflow:hidden;">'
                f'<div style="font-family:{FONT_SANS};font-size:28px;font-weight:700;letter-spacing:0.06em;'
                f'color:{palette["accent"] if is_hl else palette["text_muted"]};white-space:nowrap;'
                f'overflow:hidden;text-overflow:ellipsis;">{_esc(kicker_txt)}</div>'
                f'<div data-yf-fx="odometer" style="font-family:{FONT_NUM};font-size:{v_size}px;line-height:1.08;font-weight:700;'
                f'color:{palette["accent"] if is_hl else palette["text"]};margin-top:10px;white-space:nowrap;">'
                f'{_esc(val_txt)}</div>'
                f'<div style="font-family:{FONT_SANS};font-size:28px;line-height:1.28;font-weight:700;'
                f'color:{palette["text"]};margin-top:12px;">{_esc(cell["label"])}</div>'
                f'<p style="font-family:{FONT_SANS};font-size:28px;line-height:1.40;margin:10px 0 0 0;'
                f'color:{palette["text_secondary"]};">{_esc(cell["desc"])}</p>'
                f"</div>"
            )

        footer_el = (
            _render_source_footer(palette, source_text, page, total)
            if source_text
            else _render_footer(palette=palette, footer_text=footer_text, page=page, total=total, high_contrast_page_num=True)
        )
        body = "\n  ".join([eyebrow_el, title_el, rule_bg, rule_el, badge_el, hero_cell] + bento_nodes + [footer_el])
        return body, ["accent-rule"]

    def _render_mbb_executive_grid(
        spec: dict[str, Any],
        palette: dict[str, Any],
        page: int,
        total: int,
        deck_meta: dict[str, Any],
    ) -> tuple[str, list[str]]:
        """世界五百强 / 麦肯锡结论先行高管汇报页（支持 2–3 栏 RAG 证据卡，或左图解+右决策剖析双栏）。"""
        title = str(spec.get("title") or "通过产品结构优化与渠道提效，全年经营利润率实现 4.2pp 跃升")
        eyebrow = str(spec.get("eyebrow") or deck_meta.get("eyebrow") or "EXECUTIVE SUMMARY · 董事会经营复盘")
        source_text = str(spec.get("source") or spec.get("footer") or deck_meta.get("footer") or "内部财务台账与第三方行业基准")
        is_dark = bool(palette.get("is_dark"))

        # 顶部跟踪条（>=28px）+ 结论先行 Action Title + 进度感知 Morph 细横线
        tracker_el = (
            f'<div style="position:absolute;left:100px;top:36px;width:1720px;height:38px;">'
            f'<span style="display:inline-block;width:36px;height:4px;background:{palette["accent"]};'
            f'vertical-align:middle;margin-right:14px;"></span>'
            f'<span style="font-family:{FONT_SANS};font-size:28px;font-weight:700;letter-spacing:0.08em;'
            f'color:{palette["accent"]};vertical-align:middle;">{_esc(eyebrow)}</span>'
            f"</div>"
        )
        t_lines = _estimate_title_lines(title, 44.0, 1720.0)
        t_size = 44 if t_lines <= 2 else 38
        title_el = (
            f'<h1 class="slide-title" style="position:absolute;left:100px;top:86px;width:1720px;margin:0;'
            f'font-family:{FONT_DISPLAY};font-size:{t_size}px;line-height:1.22;font-weight:700;'
            f'color:{palette["text"]};">{_esc(title)}</h1>'
        )
        rule_top = 186 if t_lines <= 1 else (208 if t_lines <= 2 else 224)
        prog_w = max(140, min(1720, round(1720 * (page / max(1, total)))))
        rule_bg = (
            f'<div style="position:absolute;left:100px;top:{rule_top}px;'
            f'width:1720px;height:2px;background:{palette["hairline"]};"></div>'
        )
        rule_el = (
            f'<div data-morph-id="accent-rule" style="position:absolute;left:100px;top:{rule_top - 1}px;'
            f'width:{prog_w}px;height:4px;background:{palette["accent"]};border-radius:2px;"></div>'
        )
        content_top = rule_top + 24
        content_h = 960 - content_top

        # 检测是否存在原生图解或图表槽位
        raw_diagram = spec.get("diagram") or ((spec.get("diagrams") or [None])[0] if isinstance(spec.get("diagrams"), list) else None)
        raw_adv = (spec.get("advanced_charts") or [None])[0] if isinstance(spec.get("advanced_charts"), list) else None
        raw_chart = spec.get("chart") or ((spec.get("charts") or [None])[0] if isinstance(spec.get("charts"), list) else None)
        raw_takeaways = spec.get("takeaways") or spec.get("items") or []
        main_nodes: list[str] = []

        if raw_diagram or raw_adv or raw_chart:
            has_sidebar = bool(raw_takeaways) and str(spec.get("layout") or "").strip().lower() != "full"
            exhibit_w = 1140 if has_sidebar else 1720
            if raw_diagram:
                did = str(raw_diagram.get("id") if isinstance(raw_diagram, dict) else raw_diagram)
                main_nodes.append(
                    f'<div data-yf-native-diagram="{_esc_attr(did)}" '
                    f'style="position:absolute;left:100px;top:{content_top}px;width:{exhibit_w}px;height:{content_h}px;"></div>'
                )
            elif raw_adv:
                cid = str(raw_adv.get("id") if isinstance(raw_adv, dict) else raw_adv)
                main_nodes.append(
                    f'<div data-yf-advanced-chart="{_esc_attr(cid)}" '
                    f'style="position:absolute;left:100px;top:{content_top}px;width:{exhibit_w}px;height:{content_h}px;"></div>'
                )
            else:
                cid = str(raw_chart.get("id") if isinstance(raw_chart, dict) else raw_chart)
                c_attr = "data-yf-advanced-chart" if str(spec.get("chart_mode") or "").lower() == "advanced" else "data-yf-native-chart"
                main_nodes.append(
                    f'<div {c_attr}="{_esc_attr(cid)}" '
                    f'style="position:absolute;left:100px;top:{content_top}px;width:{exhibit_w}px;height:{content_h}px;"></div>'
                )

            if has_sidebar:
                sb_x, sb_w = 1268, 552
                sb_title = str(spec.get("sidebar_title") or "核心决策洞察")
                items_norm = _normalize_items(
                    raw_takeaways,
                    [{"heading": "核心判断", "body": "结合图表证据明确优先执行方向与预期收益。"}],
                    3,
                )
                row_blocks: list[str] = []
                inner_top = 86
                slot_h = max(140, (content_h - inner_top - 20) // max(1, len(items_norm)))
                for idx, it in enumerate(items_norm):
                    raw_orig = raw_takeaways[idx] if idx < len(raw_takeaways) and isinstance(raw_takeaways[idx], dict) else {}
                    rag = str(raw_orig.get("status") or raw_orig.get("rag") or "").strip()
                    rag_badge = ""
                    head_w = sb_w - 56
                    if rag:
                        rbg, rfg, rlbl = _rag_colors(rag, is_dark)
                        lbl_show = str(raw_orig.get("status_label") or rlbl)
                        badge_w = max(84, min(124, len(lbl_show) * 32 + 28))
                        head_w = sb_w - 56 - badge_w - 18
                        rag_badge = (
                            f'<div style="position:absolute;right:0px;top:{14 if idx > 0 else 0}px;width:{badge_w}px;'
                            f'padding:3px 0;border-radius:6px;background:{rbg};color:{rfg};text-align:center;'
                            f'font-family:{FONT_SANS};font-size:28px;line-height:1.25;font-weight:700;">'
                            f'{_esc(lbl_show)}</div>'
                        )
                    bt = f"border-top:1px solid {palette['hairline']};" if idx > 0 else ""
                    top_in = 16 if idx > 0 else 2
                    row_blocks.append(
                        f'<div style="position:absolute;left:28px;top:{inner_top + idx * slot_h}px;'
                        f'width:{sb_w - 56}px;height:{slot_h - 6}px;{bt}box-sizing:border-box;">'
                        f'<div style="position:absolute;left:0px;top:{top_in}px;width:{head_w}px;'
                        f'font-family:{FONT_SANS};font-size:28px;font-weight:700;line-height:1.30;'
                        f'color:{palette["text"]};">{_esc(it["heading"])}</div>'
                        f"{rag_badge}"
                        f'<p style="position:absolute;left:0px;top:{top_in + 48}px;width:{sb_w - 56}px;margin:0;'
                        f'font-family:{FONT_SANS};font-size:28px;line-height:1.42;'
                        f'color:{palette["text_secondary"]};">{_esc(it["body"])}</p>'
                        f"</div>"
                    )
                main_nodes.append(
                    f'<div style="position:absolute;left:{sb_x}px;top:{content_top}px;width:{sb_w}px;height:{content_h}px;'
                    f'border-radius:12px;background:{palette["surface"]};border:1px solid {palette["hairline"]};'
                    f'box-sizing:border-box;overflow:hidden;">'
                    f'<div style="position:absolute;left:0px;top:0px;width:{sb_w}px;height:5px;background:{palette["accent"]};"></div>'
                    f'<div style="position:absolute;left:28px;top:24px;width:{sb_w - 56}px;'
                    f'font-family:{FONT_SANS};font-size:28px;font-weight:700;letter-spacing:0.06em;'
                    f'color:{palette["accent"]};">{_esc(sb_title)}</div>'
                    f'{"".join(row_blocks)}'
                    f"</div>"
                )
        else:
            # 模式 B：可选顶部 KPI 汇总条 + 2–3 栏结构化咨询证据卡（含 RAG 状态标签）
            raw_metrics = [m for m in (spec.get("metrics") or []) if isinstance(m, dict)][:4]
            cards_top = content_top
            if raw_metrics:
                kpi_h = 138
                kw = 1720 // len(raw_metrics)
                k_parts: list[str] = []
                for ki, m in enumerate(raw_metrics):
                    bl = f"border-left:1px solid {palette['hairline']};" if ki > 0 else ""
                    delta = str(m.get("delta") or "").strip()
                    delta_html = (
                        f'<span style="display:inline-block;font-family:{FONT_NUM};font-size:28px;font-weight:700;'
                        f'color:{palette["accent"]};padding-left:14px;">&nbsp;&nbsp;{_esc(delta)}</span>'
                        if delta else ""
                    )
                    k_parts.append(
                        f'<div style="position:absolute;left:{ki * kw}px;top:0px;width:{kw}px;height:{kpi_h}px;'
                        f'padding:18px 26px;box-sizing:border-box;{bl}">'
                        f'<div style="font-family:{FONT_SANS};font-size:28px;font-weight:600;'
                        f'color:{palette["text_secondary"]};">{_esc(m.get("label") or "")}</div>'
                        f'<div style="margin-top:8px;">'
                        f'<span data-yf-fx="odometer" style="font-family:{FONT_NUM};font-size:46px;font-weight:700;'
                        f'line-height:1.05;color:{palette["text"]};">{_esc(m.get("value") or "")}</span>'
                        f"{delta_html}</div>"
                        f"</div>"
                    )
                main_nodes.append(
                    f'<div style="position:absolute;left:100px;top:{content_top}px;'
                    f'width:1720px;height:{kpi_h}px;border-radius:10px;background:{palette["surface"]};'
                    f'border:1px solid {palette["hairline"]};overflow:hidden;">{"".join(k_parts)}</div>'
                )
                cards_top = content_top + kpi_h + 22

            cards_h = 960 - cards_top
            raw_cols = spec.get("columns") or spec.get("cards") or spec.get("items") or []
            col_list = [c for c in raw_cols if isinstance(c, dict)][:3]
            if not col_list:
                col_list = [
                    {"title": "增长引擎", "status": "lead", "metric": "+28.4%", "points": ["高毛利产品线占比提升至 61%", "华东/华南大客户复购率创新高"]},
                    {"title": "运营效率", "status": "ok", "metric": "-14.2%", "points": ["交付周期由 18 天压缩至 11 天", "单客获客成本连续 3 季度下行"]},
                    {"title": "风险缓释", "status": "warn", "metric": "2 项关注", "points": ["海外供应链备货周期略拉长", "已锁定 Q3 替代料号双源验证"]},
                ]
            nc = len(col_list)
            cgap = 26
            cw = (1720 - cgap * (nc - 1)) // nc
            for ci, col in enumerate(col_list):
                cx = 100 + ci * (cw + cgap)
                is_hl = bool(col.get("highlight")) or (ci == 0 and not any(x.get("highlight") for x in col_list))
                top_bar_c = palette["accent"] if is_hl else palette["text"]
                rag = str(col.get("status") or col.get("rag") or "").strip()
                rag_html = ""
                if rag:
                    rbg, rfg, rlbl = _rag_colors(rag, is_dark)
                    rag_label = str(col.get("status_label") or rlbl)
                    rag_html = (
                        f'<div style="position:absolute;right:24px;top:24px;padding:4px 12px;border-radius:6px;'
                        f'background:{rbg};color:{rfg};font-family:{FONT_SANS};font-size:28px;font-weight:700;">'
                        f'{_esc(rag_label)}</div>'
                    )
                c_title = str(col.get("title") or col.get("heading") or f"结论维度 {ci + 1}")
                c_metric = str(col.get("metric") or col.get("value") or "").strip()
                c_points = col.get("points") if isinstance(col.get("points"), list) else []
                if not c_points and col.get("body"):
                    c_points = [str(col["body"])]
                metric_html = ""
                body_top = 108
                if c_metric:
                    metric_html = (
                        f'<div style="position:absolute;left:26px;top:96px;width:{cw - 52}px;'
                        f'font-family:{FONT_NUM};font-size:48px;font-weight:700;line-height:1.08;'
                        f'color:{palette["accent"] if is_hl else palette["text"]};">{_esc(c_metric)}</div>'
                    )
                    body_top = 168
                pts_html = "".join(
                    f'<div style="font-family:{FONT_SANS};font-size:28px;line-height:1.45;'
                    f'color:{palette["text_secondary"]};margin-bottom:16px;padding-left:22px;position:relative;">'
                    f'<span style="position:absolute;left:0px;top:0px;color:{palette["accent"]};font-weight:700;">▪</span>'
                    f'{_esc(pt)}</div>'
                    for pt in c_points[:4]
                )
                main_nodes.append(
                    f'<div style="position:absolute;left:{cx}px;top:{cards_top}px;width:{cw}px;height:{cards_h}px;'
                    f'border-radius:10px;background:{palette["surface"]};border:1px solid {palette["hairline"]};'
                    f'box-sizing:border-box;overflow:hidden;">'
                    f'<div style="position:absolute;left:0px;top:0px;width:{cw}px;height:6px;background:{top_bar_c};"></div>'
                    f'<div style="position:absolute;left:26px;top:24px;width:{cw - 196}px;'
                    f'font-family:{FONT_DISPLAY};font-size:32px;line-height:1.25;font-weight:700;'
                    f'color:{palette["text"]};">{_esc(c_title)}</div>'
                    f"{rag_html}{metric_html}"
                    f'<div style="position:absolute;left:26px;top:{body_top}px;width:{cw - 52}px;'
                    f'border-top:1px solid {palette["hairline"]};padding-top:18px;">{pts_html}</div>'
                    f"</div>"
                )

        footer_el = _render_source_footer(palette, source_text, page, total)
        body = "\n  ".join([tracker_el, title_el, rule_bg, rule_el] + main_nodes + [footer_el])
        return body, ["accent-rule"]

    def _render_harvey_matrix_compare(
        spec: dict[str, Any],
        palette: dict[str, Any],
        page: int,
        total: int,
        deck_meta: dict[str, Any],
    ) -> tuple[str, list[str]]:
        """五百强供应商评审 & 国赛金奖哈维球竞品“降维打击”矩阵页（原生矢量可编辑）。"""
        title = str(spec.get("title") or "全栈自研架构在五大核心指标上形成显著代差优势")
        eyebrow = str(spec.get("eyebrow") or deck_meta.get("eyebrow") or "COMPETITIVE BENCHMARK · 核心壁垒对标")
        takeaway_label = str(spec.get("takeaway_label") or "核心壁垒")
        takeaway = str(spec.get("takeaway") or spec.get("conclusion") or "我方方案在关键性能与全生命周期成本上同步领跑，构建可量化护城河。")
        source_text = str(spec.get("source") or spec.get("footer") or deck_meta.get("footer") or "公开技术白皮书与实测基准测试（同硬件环境）")

        tracker_el = (
            f'<div style="position:absolute;left:100px;top:36px;width:1720px;height:38px;">'
            f'<span style="display:inline-block;width:36px;height:4px;background:{palette["accent"]};'
            f'vertical-align:middle;margin-right:14px;"></span>'
            f'<span style="font-family:{FONT_SANS};font-size:28px;font-weight:700;letter-spacing:0.08em;'
            f'color:{palette["accent"]};vertical-align:middle;">{_esc(eyebrow)}</span>'
            f"</div>"
        )
        t_lines = _estimate_title_lines(title, 44.0, 1720.0)
        t_size = 44 if t_lines <= 2 else 38
        title_el = (
            f'<h1 class="slide-title" style="position:absolute;left:100px;top:86px;width:1720px;margin:0;'
            f'font-family:{FONT_DISPLAY};font-size:{t_size}px;line-height:1.22;font-weight:700;'
            f'color:{palette["text"]};">{_esc(title)}</h1>'
        )
        rule_top = 186 if t_lines <= 1 else 210
        prog_w = max(140, min(1720, round(1720 * (page / max(1, total)))))
        rule_bg = (
            f'<div style="position:absolute;left:100px;top:{rule_top}px;'
            f'width:1720px;height:2px;background:{palette["hairline"]};"></div>'
        )
        rule_el = (
            f'<div data-morph-id="accent-rule" style="position:absolute;left:100px;top:{rule_top - 1}px;'
            f'width:{prog_w}px;height:4px;background:{palette["accent"]};border-radius:2px;"></div>'
        )

        # 复用用户显式 diagram，或自动按 columns + rows 合成原生 harvey_matrix 图解
        existing_diag = spec.get("diagram") or (
            (spec.get("diagrams") or [None])[0] if isinstance(spec.get("diagrams"), list) else None
        )
        if isinstance(existing_diag, dict) and existing_diag.get("id"):
            diag_id = str(existing_diag["id"])
        else:
            diag_id = str(spec.get("diagram_id") or f"harvey-s{page:02d}")
            raw_cols = spec.get("columns") or [
                {"title": "我方方案", "subtitle": "全栈自研", "highlight": True},
                {"title": "国际方案 A", "subtitle": "闭源商业"},
                {"title": "传统方案 B", "subtitle": "外挂拼接"},
                {"title": "开源自建", "subtitle": "人工运维"},
            ]
            raw_rows = spec.get("rows") or spec.get("items") or [
                {"dimension": "端到端响应延迟", "note": "P99 实测", "scores": [100, 75, 25, 50], "values": ["12ms", "38ms", "180ms", "95ms"]},
                {"dimension": "原生可编辑保真", "note": "跨端零乱码", "scores": [100, 75, 50, 25], "values": ["100%", "85%", "60%", "需手改"]},
                {"dimension": "私有化安全合规", "note": "零外传/脱敏", "scores": [100, 25, 75, 100], "values": ["全离线", "云端受限", "需定制", "可自管"]},
                {"dimension": "综合 TCO 成本", "note": "3 年口径", "scores": [100, 25, 50, 75], "values": ["降 62%", "高订阅", "高集成", "高人力"]},
            ]
            hl_col = spec.get("highlight_col")
            if hl_col is None and not any(isinstance(c, dict) and c.get("highlight") for c in raw_cols):
                hl_col = 0
            auto_spec: dict[str, Any] = {
                "id": diag_id,
                "kind": "harvey_matrix",
                "dimension_header": str(spec.get("dimension_header") or "核心评估维度"),
                "columns": raw_cols,
                "items": raw_rows,
                "legend": spec.get("legend", True) is not False,
            }
            if hl_col is not None:
                auto_spec["highlight_col"] = hl_col
            spec.setdefault("_auto_diagrams", []).append(auto_spec)

        mat_top = rule_top + 22
        takeaway_top = 860
        mat_h = takeaway_top - mat_top - 16
        matrix_slot = (
            f'<div data-yf-native-diagram="{_esc_attr(diag_id)}" '
            f'style="position:absolute;left:100px;top:{mat_top}px;width:1720px;height:{mat_h}px;"></div>'
        )

        # 底部核心护城河结论条
        takeaway_el = (
            f'<div style="position:absolute;left:100px;top:{takeaway_top}px;width:1720px;height:100px;'
            f'border-radius:10px;background:{palette["surface"]};border:1px solid {palette["hairline"]};'
            f'box-sizing:border-box;overflow:hidden;">'
            f'<div style="position:absolute;left:0px;top:0px;width:8px;height:100px;background:{palette["accent"]};"></div>'
            f'<div style="position:absolute;left:26px;top:22px;width:184px;padding:8px 0;text-align:center;'
            f'border-radius:6px;background:{palette["accent"]};color:{palette["bg"] if palette.get("is_dark") else "#FFFFFF"};'
            f'font-family:{FONT_SANS};font-size:28px;font-weight:700;">{_esc(takeaway_label)}</div>'
            f'<div style="position:absolute;left:232px;top:24px;width:1458px;'
            f'font-family:{FONT_SANS};font-size:28px;line-height:1.36;font-weight:600;'
            f'color:{palette["text"]};">{_esc(takeaway)}</div>'
            f"</div>"
        )

        footer_el = _render_source_footer(palette, source_text, page, total)
        body = "\n  ".join([tracker_el, title_el, rule_bg, rule_el, matrix_slot, takeaway_el, footer_el])
        return body, ["accent-rule"]

    return {
        "flagship-bento-grid": _render_flagship_bento_grid,
        "mbb-executive-grid": _render_mbb_executive_grid,
        "harvey-matrix-compare": _render_harvey_matrix_compare,
    }
