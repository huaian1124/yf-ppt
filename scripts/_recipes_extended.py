"""yf-ppt 扩展版式配方子模块（100% 纯标准库，兼容 python -S）。

收纳 4 套进阶/垂类场景配方（使 scene_recipes.py 主文件保持精简）：
- swiss-data-poster：瑞士国际主义大字报数据页
- swiss-split-grid：瑞士国际主义非对称分栏页
- dual-visual-compare：双图/方案视觉对比评审页（天然衔接 frame_screenshot.py 装裱图）
- academic-paper-defense：学术答辩 Booktabs 零竖线三线实验表 + OMML 公式页
"""
from __future__ import annotations

from typing import Any

EXTENDED_RECIPE_CATALOG: dict[str, dict[str, Any]] = {
    "swiss-data-poster": {
        "name": "swiss-data-poster",
        "role": "swiss_poster",
        "default_palette": "swiss-grid",
        "morph_anchors": ["rail-track", "rail-thumb", "accent-rule"],
        "description": "瑞士国际主义大字报数据页：上半区秩序色带 + 124px 巨幅数据焦点 + 底部 3 栏纯发丝线证据网格",
        "requires_image": False,
    },
    "swiss-split-grid": {
        "name": "swiss-split-grid",
        "role": "swiss_split",
        "default_palette": "swiss-grid",
        "morph_anchors": ["stage-canvas", "rail-track", "rail-thumb", "accent-rule"],
        "description": "瑞士国际主义非对称分栏页：左栏粗黑无衬线大标 + 克莱因蓝编号索引条，右栏支持图表/图解/实拍或 2x2 指标规格网",
        "requires_image": False,
    },
    "dual-visual-compare": {
        "name": "dual-visual-compare",
        "role": "visual_compare",
        "default_palette": "apple-mist",
        "morph_anchors": ["rail-track", "rail-thumb", "accent-rule"],
        "description": "双图/前后方案视觉对比评审页：左右双等比无套娃画框（支持装裱截图）+ 极简角标 + 底部 1px 发丝线论点对照",
        "requires_image": False,
    },
    "academic-paper-defense": {
        "name": "academic-paper-defense",
        "role": "academic_defense",
        "default_palette": "xuan-paper",
        "morph_anchors": ["stage-canvas", "rail-track", "rail-thumb", "accent-rule"],
        "description": "学术答辩三线实验表与公式页：左栏研究贡献与可选 OMML 公式槽位 + 右栏 Booktabs 零竖线三线表与高亮最优行",
        "requires_image": False,
    },
    "linear-kinetic-hero": {
        "name": "linear-kinetic-hero",
        "role": "kinetic_hero",
        "default_palette": "matte-graphite",
        "morph_anchors": ["stage-canvas", "accent-rule"],
        "description": "Apple/Linear 级克制动效封面/亮点页：哑光炭灰基底 + 右侧程序化矢量主视觉（thinking-orb/liquid-metal/edge-aurora/precision-grid/clay-totem）+ 镀铬扫光大标 + 1px 流光描边指标胶囊",
        "requires_image": False,
    },
}


def build_extended_renderers(h: dict[str, Any]) -> dict[str, Any]:
    """注入 scene_recipes 共享原语，构造 4 套扩展配方的纯函数渲染器。"""
    _esc = h["_esc"]
    _esc_attr = h["_esc_attr"]
    _estimate_title_lines = h["_estimate_title_lines"]
    _get_rail_tabs = h["_get_rail_tabs"]
    _normalize_items = h["_normalize_items"]
    _render_footer = h["_render_footer"]
    _render_media_layer = h["_render_media_layer"]
    _render_rail_header = h["_render_rail_header"]
    FONT_DISPLAY = h["FONT_DISPLAY"]
    FONT_NUM = h["FONT_NUM"]
    FONT_SANS = h["FONT_SANS"]

    def _render_swiss_data_poster(
        spec: dict[str, Any],
        palette: dict[str, Any],
        page: int,
        total: int,
        deck_meta: dict[str, Any],
    ) -> tuple[str, list[str]]:
        title = spec.get("title") or "核心效率与结构性跃升"
        eyebrow = spec.get("eyebrow") or deck_meta.get("eyebrow") or "SWISS DATA POSTER"
        footer_text = spec.get("footer") or deck_meta.get("footer") or deck_meta.get("title") or "YF-PPT"
        tabs = _get_rail_tabs(spec, deck_meta)
        active_tab = int(spec.get("rail_index", 1))

        raw_metrics = spec.get("metrics") if isinstance(spec.get("metrics"), list) else []
        hero_val = str(
            spec.get("headline_value")
            or (raw_metrics[0].get("value") if raw_metrics and isinstance(raw_metrics[0], dict) else "")
            or "98.6%"
        )
        hero_lbl = str(
            spec.get("headline_label")
            or (raw_metrics[0].get("label") if raw_metrics and isinstance(raw_metrics[0], dict) else "")
            or "关键基准指标达成率"
        )

        items = _normalize_items(
            spec.get("items"),
            [
                {"index": "01", "heading": "绝对字号层级", "body": "124px 核心指标与 28px 证据文案拉开清晰视觉重心。", "meta": ""},
                {"index": "02", "heading": "克制秩序发丝线", "body": "以 1px 结构网格线替代冗余卡片底框，保持呼吸留白。", "meta": ""},
                {"index": "03", "heading": "功能性高对比色", "body": "纯黑墨字配克莱因蓝锚点，远距投屏与打印零失真。", "meta": ""},
            ],
            limit=3,
        )

        rail_html = _render_rail_header(
            palette=palette, tabs=tabs, active_index=active_tab, eyebrow=str(eyebrow)
        )
        stage_band = (
            f'<div style="position:absolute;left:0px;top:112px;'
            f'width:1920px;height:408px;background:{palette["surface"]};"></div>'
        )
        title_lines = _estimate_title_lines(title, 54.0, 900.0)
        rule_top = 164 + int(round(title_lines * 54.0 * 1.22)) + 20
        sub_note = str(spec.get("subtitle") or "").strip()
        if not sub_note or sub_note == hero_lbl:
            sub_note = "聚焦实测基准数据与多维结构证据，建立可复核交付标准。"
        sub_lines = _estimate_title_lines(sub_note, 30.0, 880.0)
        sub_top = rule_top + 24
        pillar_h = max(168, (sub_top + int(round(sub_lines * 30.0 * 1.45))) - 164)
        vertical_pillar = (
            f'<div style="position:absolute;left:104px;top:164px;'
            f'width:8px;height:{pillar_h}px;background:{palette["accent"]};"></div>'
        )
        title_el = (
            f'<h2 style="position:absolute;left:140px;top:164px;width:900px;'
            f'font-family:{FONT_SANS};font-size:54px;line-height:1.22;font-weight:700;'
            f'letter-spacing:-0.02em;color:{palette["text"]};">{_esc(title)}</h2>'
        )
        accent_bar = (
            f'<div data-morph-id="accent-rule" style="position:absolute;left:140px;top:{rule_top}px;'
            f'width:112px;height:4px;background:{palette["accent"]};"></div>'
        )
        subtitle_el = (
            f'<p style="position:absolute;left:140px;top:{sub_top}px;width:880px;'
            f'font-family:{FONT_SANS};font-size:30px;line-height:1.45;font-weight:400;'
            f'color:{palette["text_secondary"]};">{_esc(sub_note)}</p>'
        )

        val_bind = f' data-yf-value="{_esc_attr(spec.get("value_key"))}"' if spec.get("value_key") else ""
        hero_block = (
            f'<div style="position:absolute;left:1140px;top:168px;width:676px;text-align:right;">'
            f'<div{val_bind} style="font-family:{FONT_NUM};font-size:124px;line-height:1.0;'
            f'font-weight:700;letter-spacing:-0.03em;color:{palette["accent"]};white-space:nowrap;">'
            f'{_esc(hero_val)}</div>'
            f'<div style="font-family:{FONT_SANS};font-size:28px;line-height:1.38;font-weight:600;'
            f'color:{palette["text"]};margin-top:20px;">{_esc(hero_lbl)}</div>'
            f'</div>'
        )

        col_count = max(2, min(3, len(items)))
        gap = 48
        total_w = 1712
        col_w = int((total_w - gap * (col_count - 1)) / col_count)
        col_blocks: list[str] = []
        for idx, item in enumerate(items[:col_count]):
            x = 104 + idx * (col_w + gap)
            top_border = palette["accent"] if idx == 0 else palette["text"]
            idx_color = palette["accent"] if idx == 0 else palette["text"]
            col_blocks.append(
                f'<div style="position:absolute;left:{x}px;top:564px;width:{col_w}px;'
                f'border-top:3px solid {top_border};padding-top:20px;">'
                f'<div style="font-family:{FONT_NUM};font-size:36px;line-height:1.1;font-weight:700;'
                f'letter-spacing:0.04em;color:{idx_color};">{_esc(item["index"])}</div>'
                f'<div style="font-family:{FONT_SANS};font-size:32px;line-height:1.32;font-weight:700;'
                f'color:{palette["text"]};margin-top:12px;margin-bottom:10px;">{_esc(item["heading"])}</div>'
                f'<p style="font-family:{FONT_SANS};font-size:28px;line-height:1.48;'
                f'color:{palette["text_secondary"]};">{_esc(item["body"])}</p>'
                f'</div>'
            )

        footer_el = _render_footer(
            palette=palette, footer_text=str(footer_text), page=page, total=total, high_contrast_page_num=True
        )
        body = "\n  ".join(
            [stage_band, rail_html, vertical_pillar, title_el, accent_bar, subtitle_el, hero_block]
            + col_blocks
            + [footer_el]
        )
        return body, ["rail-track", "rail-thumb", "accent-rule"]

    def _render_swiss_split_grid(
        spec: dict[str, Any],
        palette: dict[str, Any],
        page: int,
        total: int,
        deck_meta: dict[str, Any],
    ) -> tuple[str, list[str]]:
        title = spec.get("title") or "瑞士非对称结构拆解"
        eyebrow = spec.get("eyebrow") or deck_meta.get("eyebrow") or "SWISS GRID SYSTEM"
        footer_text = spec.get("footer") or deck_meta.get("footer") or deck_meta.get("title") or "YF-PPT"
        tabs = _get_rail_tabs(spec, deck_meta)
        active_tab = int(spec.get("rail_index", 1))

        items = _normalize_items(
            spec.get("items"),
            [
                {"index": "01", "heading": "42/58 非对称模数", "body": "左栏承载核心主张与序号锚点，右栏聚焦结构或实证。", "meta": ""},
                {"index": "02", "heading": "零冗余修饰元素", "body": "仅保留发丝分割线与克莱因蓝编号，信息密度高而清爽。", "meta": ""},
                {"index": "03", "heading": "多模态右栏适配", "body": "原生支持结构图解、高阶图表、装裱截图与 2×2 规格网格。", "meta": ""},
            ],
            limit=3,
        )

        rail_html = _render_rail_header(
            palette=palette, tabs=tabs, active_index=active_tab, eyebrow=str(eyebrow)
        )
        stage_left = (
            f'<div data-morph-id="stage-canvas" style="position:absolute;left:0px;top:112px;'
            f'width:760px;height:968px;background:{palette["surface"]};"></div>'
        )
        title_lines = _estimate_title_lines(title, 52.0, 608.0)
        rule_top = 156 + int(round(title_lines * 52.0 * 1.22)) + 20
        title_el = (
            f'<h2 style="position:absolute;left:104px;top:156px;width:608px;'
            f'font-family:{FONT_SANS};font-size:52px;line-height:1.22;font-weight:700;'
            f'letter-spacing:-0.02em;color:{palette["text"]};">{_esc(title)}</h2>'
        )
        rule_el = (
            f'<div data-morph-id="accent-rule" style="position:absolute;left:104px;top:{rule_top}px;'
            f'width:112px;height:4px;background:{palette["accent"]};"></div>'
        )

        item_blocks: list[str] = []
        start_y = rule_top + 38
        step_y = 204 if len(items) == 3 else 252
        for idx, item in enumerate(items):
            y = start_y + idx * step_y
            item_blocks.append(
                f'<div style="position:absolute;left:104px;top:{y}px;width:608px;'
                f'border-top:1px solid {palette["hairline"]};padding-top:16px;">'
                f'<div style="font-family:{FONT_SANS};font-size:30px;line-height:1.3;font-weight:700;'
                f'color:{palette["text"]};margin-bottom:8px;">'
                f'<span style="font-family:{FONT_NUM};color:{palette["accent"]};">{_esc(item["index"])}</span>'
                f'&#8194;{_esc(item["heading"])}</div>'
                f'<p style="font-family:{FONT_SANS};font-size:28px;line-height:1.45;'
                f'color:{palette["text_secondary"]};">{_esc(item["body"])}</p>'
                f'</div>'
            )

        right_nodes: list[str] = []
        raw_diagram = spec.get("diagram")
        raw_chart = spec.get("chart")
        image_src = spec.get("image")
        if raw_diagram:
            diag_id = str(raw_diagram.get("id") if isinstance(raw_diagram, dict) else raw_diagram)
            right_nodes.append(
                f'<div data-yf-native-diagram="{_esc_attr(diag_id)}" '
                f'style="position:absolute;left:812px;top:156px;width:1004px;height:780px;"></div>'
            )
        elif raw_chart:
            chart_id = str(raw_chart.get("id") if isinstance(raw_chart, dict) else raw_chart)
            chart_mode = str(spec.get("chart_mode") or "native").strip().lower()
            chart_attr = "data-yf-advanced-chart" if chart_mode == "advanced" else "data-yf-native-chart"
            right_nodes.append(
                f'<div {chart_attr}="{_esc_attr(chart_id)}" '
                f'style="position:absolute;left:812px;top:156px;width:1004px;height:780px;"></div>'
            )
        elif image_src:
            right_nodes.append(
                _render_media_layer(
                    image_src,
                    morph_id="hero-plate",
                    style=(
                        f"position:absolute;left:812px;top:156px;width:1004px;height:760px;"
                        f"border:1px solid {palette['hairline']};overflow:hidden;"
                    ),
                    palette=palette,
                    alt="瑞士分栏右幅视觉素材",
                )
            )
        else:
            raw_metrics = spec.get("metrics") if isinstance(spec.get("metrics"), list) else []
            grid_cells: list[dict[str, str]] = []
            for m in raw_metrics[:4]:
                if isinstance(m, dict):
                    grid_cells.append({
                        "val": str(m.get("value") or m.get("num") or "--"),
                        "lbl": str(m.get("label") or m.get("title") or "核心维度"),
                        "desc": str(m.get("desc") or m.get("body") or "依据原始资料结构化提取的定量指标。"),
                    })
            while len(grid_cells) < 4:
                ci = len(grid_cells)
                src_it = items[ci % len(items)]
                grid_cells.append({
                    "val": f"0{ci + 1}",
                    "lbl": src_it["heading"],
                    "desc": src_it["body"],
                })
            cell_w, cell_h = 480, 356
            for ci, cell in enumerate(grid_cells[:4]):
                cx = 812 + (ci % 2) * (cell_w + 44)
                cy = 156 + (ci // 2) * (cell_h + 44)
                top_border = palette["accent"] if ci == 0 else palette["text"]
                right_nodes.append(
                    f'<div style="position:absolute;left:{cx}px;top:{cy}px;width:{cell_w}px;height:{cell_h}px;'
                    f'border-top:3px solid {top_border};padding-top:24px;">'
                    f'<div style="font-family:{FONT_NUM};font-size:64px;line-height:1.05;font-weight:700;'
                    f'color:{palette["accent"] if ci == 0 else palette["text"]};white-space:nowrap;">'
                    f'{_esc(cell["val"])}</div>'
                    f'<div style="font-family:{FONT_SANS};font-size:30px;line-height:1.32;font-weight:700;'
                    f'color:{palette["text"]};margin-top:18px;margin-bottom:10px;">{_esc(cell["lbl"])}</div>'
                    f'<p style="font-family:{FONT_SANS};font-size:28px;line-height:1.45;'
                    f'color:{palette["text_secondary"]};">{_esc(cell["desc"])}</p>'
                    f'</div>'
                )

        footer_el = _render_footer(
            palette=palette, footer_text=str(footer_text), page=page, total=total, high_contrast_page_num=True
        )
        body = "\n  ".join(
            [stage_left, rail_html, title_el, rule_el] + item_blocks + right_nodes + [footer_el]
        )
        return body, ["stage-canvas", "rail-track", "rail-thumb", "accent-rule"]

    def _render_dual_visual_compare(
        spec: dict[str, Any],
        palette: dict[str, Any],
        page: int,
        total: int,
        deck_meta: dict[str, Any],
    ) -> tuple[str, list[str]]:
        title = spec.get("title") or "双方案视觉对照与实测评审"
        eyebrow = spec.get("eyebrow") or deck_meta.get("eyebrow") or "VISUAL COMPARISON"
        footer_text = spec.get("footer") or deck_meta.get("footer") or deck_meta.get("title") or "YF-PPT"
        tabs = _get_rail_tabs(spec, deck_meta)
        active_tab = int(spec.get("rail_index", 1))

        left_cfg = spec.get("left") if isinstance(spec.get("left"), dict) else {}
        right_cfg = spec.get("right") if isinstance(spec.get("right"), dict) else {}
        l_tag = str(left_cfg.get("tag") or spec.get("left_tag") or "BASELINE · 改版前")
        r_tag = str(right_cfg.get("tag") or spec.get("right_tag") or "TARGET · 升级后")
        l_title = str(left_cfg.get("title") or spec.get("left_title") or "传统静态稿件流程")
        r_title = str(right_cfg.get("title") or spec.get("right_title") or "双端协同与装裱闭环")
        l_body = str(left_cfg.get("body") or spec.get("left_body") or "人工截图拼贴易裁剪变形，改字后需跨文件反复重导。")
        r_body = str(right_cfg.get("body") or spec.get("right_body") or "程序化无裁切托底装裱配局部脱敏，网页直改秒级回写同步。")
        l_img = left_cfg.get("image") or spec.get("left_image")
        r_img = right_cfg.get("image") or spec.get("right_image")

        rail_html = _render_rail_header(
            palette=palette, tabs=tabs, active_index=active_tab, eyebrow=str(eyebrow)
        )
        stage_top = (
            f'<div style="position:absolute;left:0px;top:112px;'
            f'width:1920px;height:142px;background:{palette["surface"]};"></div>'
        )
        title_el = (
            f'<h2 style="position:absolute;left:104px;top:138px;width:1320px;'
            f'font-family:{FONT_DISPLAY};font-size:48px;line-height:1.22;font-weight:600;'
            f'color:{palette["text"]};">{_esc(title)}</h2>'
        )
        rule_el = (
            f'<div data-morph-id="accent-rule" style="position:absolute;left:104px;top:216px;'
            f'width:112px;height:3px;background:{palette["accent"]};"></div>'
        )

        col_w = 824
        frame_h = 468
        cols_html: list[str] = []
        for idx, (cx, tag, c_title, c_body, img_src, is_target) in enumerate([
            (104, l_tag, l_title, l_body, l_img, False),
            (992, r_tag, r_title, r_body, r_img, True),
        ]):
            border_col = palette["accent"] if is_target else palette["hairline_strong"]
            tag_col = palette["accent"] if is_target else palette["text_secondary"]
            cols_html.append(
                f'<div style="position:absolute;left:{cx}px;top:276px;width:{col_w}px;'
                f'font-family:{FONT_NUM};font-size:28px;line-height:1.2;font-weight:700;'
                f'letter-spacing:0.08em;color:{tag_col};">{_esc(tag)}</div>'
            )
            if img_src:
                cols_html.append(
                    _render_media_layer(
                        img_src,
                        morph_id="hero-plate" if is_target else None,
                        style=(
                            f"position:absolute;left:{cx}px;top:322px;width:{col_w}px;height:{frame_h}px;"
                            f"border-top:3px solid {border_col};border-bottom:1px solid {palette['hairline']};"
                            f"overflow:hidden;background:{palette['surface']};"
                        ),
                        palette=palette,
                        alt=c_title,
                        fallback_variant=idx,
                    )
                )
            else:
                # 无图时呈现结构化对照摘要面板，杜绝空画框与底部正文重复
                metric_v = str((right_cfg if is_target else left_cfg).get("metric") or ("98.6%" if is_target else "61.0%"))
                metric_l = str((right_cfg if is_target else left_cfg).get("metric_label") or ("一次验收通过率" if is_target else "手工基线通过率"))
                metric_sub = str((right_cfg if is_target else left_cfg).get("metric_note") or ("全链路自动化质检与双端像素对齐" if is_target else "人工对照拼贴，修改返工率高"))
                cols_html.append(
                    f'<div style="position:absolute;left:{cx}px;top:322px;width:{col_w}px;height:{frame_h}px;'
                    f'border-top:3px solid {border_col};background:{palette["surface"]};padding:52px 44px;box-sizing:border-box;">'
                    f'<div style="font-family:{FONT_NUM};font-size:112px;line-height:1.0;font-weight:700;'
                    f'color:{palette["accent"] if is_target else palette["text"]};">{_esc(metric_v)}</div>'
                    f'<div style="font-family:{FONT_SANS};font-size:32px;line-height:1.35;font-weight:600;'
                    f'color:{palette["text"]};margin-top:22px;">{_esc(metric_l)}</div>'
                    f'<div style="width:72px;height:2px;background:{border_col};margin:28px 0 22px 0;"></div>'
                    f'<p style="font-family:{FONT_SANS};font-size:28px;line-height:1.5;color:{palette["text_secondary"]};">'
                    f'{_esc(metric_sub)}</p>'
                    f'</div>'
                )

            cols_html.append(
                f'<div style="position:absolute;left:{cx}px;top:808px;width:{col_w}px;'
                f'border-top:1px solid {palette["hairline"]};padding-top:14px;">'
                f'<div style="font-family:{FONT_DISPLAY};font-size:30px;line-height:1.3;font-weight:600;'
                f'color:{palette["text"]};margin-bottom:6px;">{_esc(c_title)}</div>'
                f'<p style="font-family:{FONT_SANS};font-size:28px;line-height:1.42;'
                f'color:{palette["text_secondary"]};">{_esc(c_body)}</p>'
                f'</div>'
            )

        footer_el = _render_footer(
            palette=palette, footer_text=str(footer_text), page=page, total=total, high_contrast_page_num=True
        )
        body = "\n  ".join([stage_top, rail_html, title_el, rule_el] + cols_html + [footer_el])
        return body, ["rail-track", "rail-thumb", "accent-rule"]

    def _render_academic_paper_defense(
        spec: dict[str, Any],
        palette: dict[str, Any],
        page: int,
        total: int,
        deck_meta: dict[str, Any],
    ) -> tuple[str, list[str]]:
        title = spec.get("title") or "核心消融实验与定量显著性验证"
        eyebrow = spec.get("eyebrow") or deck_meta.get("eyebrow") or "ACADEMIC DEFENSE · EXPERIMENTS"
        footer_text = spec.get("footer") or deck_meta.get("footer") or deck_meta.get("title") or "YF-PPT"
        tabs = _get_rail_tabs(spec, deck_meta)
        active_tab = int(spec.get("rail_index", 1))

        items = _normalize_items(
            spec.get("items"),
            [
                {"index": "01", "heading": "主指标显著领先", "body": "在 3 组公开基准上较强基线平均提升 +4.8 个百分点。", "meta": ""},
                {"index": "02", "heading": "消融边界清晰", "body": "移除空间锚点约束后一致性下降 6.1%，证明结构设计有效。", "meta": ""},
            ],
            limit=2,
        )

        raw_math = spec.get("math_block")
        math_id = str(
            raw_math.get("id") if isinstance(raw_math, dict) and raw_math.get("id")
            else (raw_math if isinstance(raw_math, str) else "")
        ).strip()

        raw_table = spec.get("table") if isinstance(spec.get("table"), dict) else {}
        headers = list(raw_table.get("headers") or ["方法 / 模型", "Acc (%)", "F1 (%)", "延迟 (ms)"])
        rows = list(raw_table.get("rows") or [
            ["Baseline-V1", "84.2", "82.9", "42.5"],
            ["Ablation w/o Morph", "87.1", "86.0", "35.8"],
            ["Ours (Full)", "91.8", "90.7", "28.4"],
        ])
        highlight_row = int(raw_table.get("highlight_row", len(rows) - 1))
        table_caption = str(raw_table.get("caption") or "表 1：公开基准定量对比（加粗为最优结果，5 次随机种子均值）")

        rail_html = _render_rail_header(
            palette=palette, tabs=tabs, active_index=active_tab, eyebrow=str(eyebrow)
        )
        stage_left = (
            f'<div data-morph-id="stage-canvas" style="position:absolute;left:0px;top:112px;'
            f'width:700px;height:968px;background:{palette["surface"]};"></div>'
        )
        title_lines = _estimate_title_lines(title, 42.0, 560.0)
        rule_top = 152 + int(round(title_lines * 42.0 * 1.24)) + 18
        title_el = (
            f'<h2 style="position:absolute;left:104px;top:152px;width:560px;'
            f'font-family:{FONT_DISPLAY};font-size:42px;line-height:1.24;font-weight:600;'
            f'color:{palette["text"]};">{_esc(title)}</h2>'
        )
        rule_el = (
            f'<div data-morph-id="accent-rule" style="position:absolute;left:104px;top:{rule_top}px;'
            f'width:96px;height:3px;background:{palette["accent"]};"></div>'
        )

        item_blocks: list[str] = []
        start_y = rule_top + 30
        step_y = 196 if math_id else 244
        for idx, item in enumerate(items):
            y = start_y + idx * step_y
            item_blocks.append(
                f'<div style="position:absolute;left:104px;top:{y}px;width:560px;'
                f'border-top:1px solid {palette["hairline"]};padding-top:16px;">'
                f'<div style="font-family:{FONT_DISPLAY};font-size:30px;line-height:1.3;font-weight:600;'
                f'color:{palette["text"]};margin-bottom:8px;">'
                f'<span style="font-family:{FONT_NUM};color:{palette["accent"]};">{_esc(item["index"])}</span>'
                f'&#8194;{_esc(item["heading"])}</div>'
                f'<p style="font-family:{FONT_SANS};font-size:28px;line-height:1.45;'
                f'color:{palette["text_secondary"]};">{_esc(item["body"])}</p>'
                f'</div>'
            )

        math_nodes: list[str] = []
        if math_id:
            math_top = max(752, start_y + len(items) * step_y + 12)
            math_nodes.append(
                f'<div style="position:absolute;left:104px;top:{math_top - 10}px;width:560px;'
                f'height:1px;background:{palette["hairline"]};"></div>'
            )
            math_nodes.append(
                f'<div data-yf-math="{_esc_attr(math_id)}" '
                f'style="position:absolute;left:104px;top:{math_top}px;width:560px;height:140px;"></div>'
            )

        # 右栏严格 Booktabs 零竖线三线实验表（无表体内部横线，加高行距消除下方空洞）
        visible_rows = rows[:6]
        row_pad_v = 30 if len(visible_rows) <= 4 else 22
        th_cells = "".join(
            f'<th style="padding:22px 18px;text-align:{"left" if ci == 0 else "right"};'
            f'font-family:{FONT_SANS};font-size:28px;font-weight:700;color:{palette["text"]};'
            f'border-top:3px solid {palette["text"]};border-bottom:2px solid {palette["text"]};'
            f'border-left:none;border-right:none;">{_esc(h_txt)}</th>'
            for ci, h_txt in enumerate(headers)
        )
        tr_rows: list[str] = []
        for r_i, row in enumerate(visible_rows):
            is_hl = r_i == highlight_row
            is_last = r_i == len(visible_rows) - 1
            bg_row = palette["surface"] if is_hl else "transparent"
            bottom_b = f'3px solid {palette["text"]}' if is_last else "none"
            tds = "".join(
                f'<td style="padding:{row_pad_v}px 18px;text-align:{"left" if ci == 0 else "right"};'
                f'font-family:{FONT_SANS if ci == 0 else FONT_NUM};font-size:28px;'
                f'font-weight:{"700" if is_hl else "400"};'
                f'color:{palette["accent"] if (is_hl and ci > 0) else palette["text"]};'
                f'background:{bg_row};border-bottom:{bottom_b};border-left:none;border-right:none;">'
                f'{_esc(val)}</td>'
                for ci, val in enumerate(row[: len(headers)])
            )
            tr_rows.append(f"<tr>{tds}</tr>")

        table_block = (
            f'<div style="position:absolute;left:756px;top:164px;width:1060px;">'
            f'<div style="font-family:{FONT_DISPLAY};font-size:28px;line-height:1.35;font-weight:600;'
            f'color:{palette["text"]};margin-bottom:24px;">{_esc(table_caption)}</div>'
            f'<table style="width:100%;border-collapse:collapse;border-spacing:0;table-layout:auto;">'
            f'<thead><tr>{th_cells}</tr></thead>'
            f'<tbody>{"".join(tr_rows)}</tbody>'
            f'</table>'
            f'</div>'
        )
        est_table_h = 84 + 80 + len(visible_rows) * (row_pad_v * 2 + 38)
        fn_top = min(844, max(690, 164 + est_table_h + 44))
        footnote_text = str(spec.get("footnote") or "注：全部实验在相同硬件与测试集口径下完成，零竖线三线表遵循 Booktabs 排版规范。")
        footnote_el = (
            f'<div style="position:absolute;left:756px;top:{fn_top}px;width:1060px;'
            f'border-top:1px solid {palette["hairline"]};padding-top:18px;'
            f'font-family:{FONT_SANS};font-size:28px;line-height:1.48;color:{palette["text_secondary"]};">'
            f'{_esc(footnote_text)}</div>'
        )

        footer_el = _render_footer(
            palette=palette, footer_text=str(footer_text), page=page, total=total, high_contrast_page_num=True
        )
        body = "\n  ".join(
            [stage_left, rail_html, title_el, rule_el]
            + item_blocks
            + math_nodes
            + [table_block, footnote_el, footer_el]
        )
        return body, ["stage-canvas", "rail-track", "rail-thumb", "accent-rule"]

    def _render_linear_kinetic_hero(
        spec: dict[str, Any],
        palette: dict[str, Any],
        page: int,
        total: int,
        deck_meta: dict[str, Any],
    ) -> tuple[str, list[str]]:
        """Apple/Linear 级高克制动效封面与亮点页（无外图自动生成程序化矢量主视觉）。"""
        title = spec.get("title") or deck_meta.get("title") or "克制光影下的秩序美学"
        subtitle = spec.get("subtitle") or deck_meta.get("subtitle") or "以极简哑光基底与限域微交互，让核心架构与关键指标成为唯一焦点"
        eyebrow = spec.get("eyebrow") or deck_meta.get("eyebrow") or "KEYNOTE ARCHITECTURE"
        footer_text = spec.get("footer") or deck_meta.get("footer") or deck_meta.get("title") or "年度架构发布"
        art_style = str(spec.get("art_style") or "thinking-orb").strip().lower()
        seed = int(spec.get("seed") or (42 + page * 7))

        image_src = spec.get("image")
        if image_src:
            bg_visual = _render_media_layer(
                image_src,
                morph_id="scene-bg",
                style="position:absolute;left:0px;top:0px;width:1920px;height:1080px;object-fit:cover;pointer-events:none;",
                palette=palette,
                alt=str(title),
            )
        else:
            from procedural_art import ART_STYLES, generate_art_svg

            safe_style = art_style if art_style in ART_STYLES else "thinking-orb"
            svg_markup = generate_art_svg(
                safe_style,
                palette=palette["name"],
                width=1920,
                height=1080,
                seed=seed,
                quiet_side="left",
            )
            bg_visual = (
                '<div style="position:absolute;left:0px;top:0px;width:1920px;height:1080px;'
                'pointer-events:none;overflow:hidden;">'
                f"{svg_markup}</div>"
            )

        stage_bar = (
            f'<div data-morph-id="stage-canvas" style="position:absolute;left:120px;top:716px;'
            f'width:840px;height:176px;border-radius:18px;background:{palette["surface"]};'
            f'border:1px solid {palette["hairline"]};"></div>'
        )
        rule_el = (
            f'<div data-morph-id="accent-rule" style="position:absolute;left:120px;top:212px;'
            f'width:88px;height:3px;background:{palette["accent"]};"></div>'
        )
        eyebrow_el = (
            f'<div data-yf-fx="blur-reveal" data-yf-fx-delay="0" '
            f'style="position:absolute;left:120px;top:244px;width:900px;'
            f'font-family:{FONT_SANS};font-size:28px;font-weight:600;letter-spacing:0.14em;'
            f'color:{palette["text_secondary"]};">{_esc(eyebrow)}</div>'
        )
        title_lines = _estimate_title_lines(str(title), 76.0, 960.0)
        title_size = 76 if title_lines <= 2 else 64
        title_el = (
            f'<h1 data-yf-fx="metal-sheen" class="slide-title" '
            f'style="position:absolute;left:120px;top:304px;width:960px;margin:0;'
            f'font-family:{FONT_DISPLAY};font-size:{title_size}px;line-height:1.16;font-weight:700;'
            f'color:{palette["text"]};">{_esc(title)}</h1>'
        )
        sub_top = 304 + round(title_lines * title_size * 1.18) + 34
        sub_el = (
            f'<p data-yf-fx="blur-reveal" data-yf-fx-delay="120" '
            f'style="position:absolute;left:120px;top:{min(sub_top, 558)}px;width:820px;margin:0;'
            f'font-family:{FONT_SANS};font-size:30px;line-height:1.54;color:{palette["text_secondary"]};">'
            f"{_esc(subtitle)}</p>"
        )

        # 底部 1px 流光描边触感指标条（最多 3 组 KPI，配 odometer 滚动计数）
        raw_metrics = spec.get("metrics") if isinstance(spec.get("metrics"), list) else []
        metrics = [m for m in raw_metrics if isinstance(m, dict)][:3]
        if not metrics:
            metrics = [
                {"value": "60 fps", "label": "离线网页动效帧率"},
                {"value": "2560px", "label": "程序化 2K 视觉底图"},
                {"value": "100%", "label": "原生可编辑 PPTX"},
            ]
        col_w = 840 // max(1, len(metrics))
        kpi_cols: list[str] = []
        for idx, m in enumerate(metrics):
            val = str(m.get("value") or "")
            lbl = str(m.get("label") or "")
            border_l = f"border-left:1px solid {palette['hairline']};" if idx > 0 else ""
            kpi_cols.append(
                f'<div style="position:absolute;left:{idx * col_w}px;top:0px;width:{col_w}px;height:176px;'
                f'padding:26px 26px;box-sizing:border-box;{border_l}">'
                f'<div data-yf-fx="odometer" style="font-family:{FONT_NUM};font-size:42px;font-weight:700;'
                f'line-height:1.12;color:{palette["text"]};margin-bottom:12px;white-space:nowrap;">{_esc(val)}</div>'
                f'<div style="font-family:{FONT_SANS};font-size:28px;line-height:1.34;'
                f'color:{palette["text"]};opacity:0.86;">{_esc(lbl)}</div>'
                f"</div>"
            )
        kpi_strip = (
            f'<div class="yf-border-beam yf-spotlight" style="position:absolute;left:120px;top:716px;'
            f'width:840px;height:176px;border-radius:18px;">'
            f'{"".join(kpi_cols)}</div>'
        )
        footer_el = _render_footer(
            palette=palette, footer_text=str(footer_text), page=page, total=total, high_contrast_page_num=True
        )
        body = "\n  ".join([bg_visual, stage_bar, rule_el, eyebrow_el, title_el, sub_el, kpi_strip, footer_el])
        return body, ["stage-canvas", "accent-rule"]

    return {
        "swiss-data-poster": _render_swiss_data_poster,
        "swiss-split-grid": _render_swiss_split_grid,
        "dual-visual-compare": _render_dual_visual_compare,
        "academic-paper-defense": _render_academic_paper_defense,
        "linear-kinetic-hero": _render_linear_kinetic_hero,
    }
