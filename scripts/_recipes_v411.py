"""yf-ppt v4.11.0 电影感三维纵深 × 原生字符飞组 × 2.39:1 宽银幕三配方（100% 纯标准库，兼容 python -S）。

全色板通用（21 套非 Tailwind 策展色板自适应），打破单一题材束缚，为任意发布会/建筑/科技/文化大片提供顶流运镜骨架：
- depth-sandwich-hero：字图穿插 3 层视差景深封面/章节（Z0 远景底图 + Z1 168px 原生可编辑巨字 + Z2 前景羽化剪影局部遮字）
- kinetic-type-manifesto：原生 `morph-char`（option="byChar"）汉字飞字重组宣言页（图动之外的文字级呼吸与重构）
- cinematic-split-lens：电影 2.39:1 宽银幕分镜切片页（主宽银幕镜头 + 错落副画幅特写 + 极简胶片级角标）
"""
from __future__ import annotations

from typing import Any

V411_RECIPE_CATALOG: dict[str, dict[str, Any]] = {
    "depth-sandwich-hero": {
        "name": "depth-sandwich-hero",
        "role": "cover",
        "default_palette": "matte-graphite",
        "morph_anchors": ["depth-bg", "depth-title", "depth-fg", "accent-rule"],
        "description": "字图穿插 3 层景深大片封面/章节：Z0 远景底图 + Z1 168px 原生可编辑巨字 + Z2 前景羽化剪影轻遮笔画，支持跨页 3 层错速视差 Morph",
        "requires_image": False,
    },
    "kinetic-type-manifesto": {
        "name": "kinetic-type-manifesto",
        "role": "statement",
        "default_palette": "matte-graphite",
        "morph_anchors": ["kinetic-headline", "accent-rule"],
        "description": "原生 morph-char 汉字飞字重组宣言页：启用 PowerPoint option='byChar' 与网页逐字 FLIP，让大字跨页拆解飞移重组",
        "requires_image": False,
    },
    "cinematic-split-lens": {
        "name": "cinematic-split-lens",
        "role": "cinematic_lens",
        "default_palette": "matte-graphite",
        "morph_anchors": ["lens-wide", "lens-detail", "kinetic-headline", "accent-rule"],
        "description": "电影 2.39:1 宽银幕分镜切片页：超宽主镜头 + 不对称副画幅特写 + 极简胶片级角标，零卡片套娃",
        "requires_image": False,
    },
    "macro-lens-zoom": {
        "name": "macro-lens-zoom",
        "role": "macro_zoom",
        "default_palette": "obsidian-silver",
        "morph_anchors": ["lens-hero", "accent-rule"],
        "description": "原生 2K 镜窗推拉特写页：复用前页同一 2K 原图并通过 data-yf-lens 输出原生 OOXML <a:srcRect> 60fps 镜头推进 + 侧栏微距注解",
        "requires_image": False,
    },
}


def build_v411_renderers(h: dict[str, Any]) -> dict[str, Any]:
    """注入 scene_recipes 共享原语，构造 3 套 v4.11.0 电影感三配方渲染器。"""
    _esc = h["_esc"]
    _esc_attr = h["_esc_attr"]
    _normalize_items = h["_normalize_items"]
    _render_footer = h["_render_footer"]
    FONT_DISPLAY = h["FONT_DISPLAY"]
    FONT_NUM = h["FONT_NUM"]
    FONT_SANS = h["FONT_SANS"]

    def _render_depth_sandwich_hero(
        spec: dict[str, Any],
        palette: dict[str, Any],
        page: int,
        total: int,
        deck_meta: dict[str, Any],
    ) -> tuple[str, list[str]]:
        title = str(spec.get("title") or deck_meta.get("title") or "光筑未来").strip()
        eyebrow = str(spec.get("eyebrow") or deck_meta.get("eyebrow") or "ARCHITECTURAL LIGHT · 2026").strip()
        subtitle = str(spec.get("subtitle") or deck_meta.get("subtitle") or "以极简光影与三层纵深，重构当代城市精神地标").strip()
        caption = str(spec.get("caption") or deck_meta.get("footer") or "2026 年度视觉与空间提案").strip()
        bg_img = str(spec.get("image") or spec.get("bg_image") or "").strip()
        fg_img = str(spec.get("fg_image") or "").strip()

        # Z0 远景底景层（带独立 morph 锚点，供下页做慢速视差微缩）
        if bg_img:
            bg_node = (
                f'<img data-morph-id="depth-bg" src="{_esc_attr(bg_img)}" alt="远景景深底图" '
                f'style="position:absolute;left:0px;top:0px;width:1920px;height:1080px;object-fit:cover;pointer-events:none;"/>'
            )
        else:
            bg_node = (
                f'<div data-morph-id="depth-bg" '
                f'style="position:absolute;left:0px;top:0px;width:1920px;height:1080px;'
                f'background:{palette["fallback_gradient"]};pointer-events:none;"></div>'
            )

        # 轻度顶部暗角保护眉标与中层大字对比度
        scrim_node = (
            f'<div style="position:absolute;left:0px;top:0px;width:1920px;height:520px;'
            f'background:linear-gradient(180deg, {palette["scrim_start"]} 0%, {palette["scrim_mid"]} 42%, {palette["scrim_end"]} 100%);'
            f'pointer-events:none;"></div>'
        )

        # Z1 中层超巨幅原生可编辑展示大字（置于前景抠图之下，产生真 3D 字图穿插景深）
        title_px = 176 if len(title) <= 6 else (136 if len(title) <= 10 else 104)
        title_node = (
            f'<h1 class="slide-title" data-morph-id="depth-title" '
            f'style="position:absolute;left:96px;top:246px;width:1728px;margin:0;text-align:center;'
            f'font-family:{FONT_DISPLAY};font-size:{title_px}px;line-height:1.08;font-weight:700;'
            f'letter-spacing:0.12em;color:{palette["text"]};">{_esc(title)}</h1>'
        )

        # Z2 前景羽化主体剪影层（轻遮大字局部底缘 10%–20%，绝不阻断识字，下页高速错位推开！）
        if fg_img:
            fg_node = (
                f'<img data-morph-id="depth-fg" src="{_esc_attr(fg_img)}" alt="前景景深主体" '
                f'style="position:absolute;left:0px;top:0px;width:1920px;height:1080px;object-fit:cover;pointer-events:none;"/>'
            )
        else:
            # 无外图时用克制建筑单色剪影 SVG 演示三层景深关系
            sil_fill = "#1E222A" if palette.get("is_dark") else "#D7D2C8"
            fg_node = (
                f'<div data-morph-id="depth-fg" style="position:absolute;left:640px;top:370px;width:640px;height:710px;pointer-events:none;">'
                f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 640 710" style="width:100%;height:100%;display:block;">'
                f'<path d="M180,710 L268,96 L320,42 L372,96 L460,710 Z" fill="{sil_fill}" fill-opacity="0.92"/>'
                f'<path d="M268,96 L320,42 L372,96" fill="none" stroke="{palette["accent"]}" stroke-width="2.5" stroke-opacity="0.82"/>'
                f"</svg></div>"
            )

        # 底部保护渐晕 + 极简副题/落款条（置于最顶层保证 100% 清晰可读）
        bottom_scrim = (
            f'<div style="position:absolute;left:0px;top:760px;width:1920px;height:320px;'
            f'background:linear-gradient(0deg, {palette["scrim_start"]} 0%, {palette["scrim_mid"]} 55%, {palette["scrim_end"]} 100%);'
            f'pointer-events:none;"></div>'
        )

        body = "\n  ".join([
            bg_node,
            scrim_node,
            title_node,
            fg_node,
            bottom_scrim,
            f'<div style="position:absolute;left:112px;top:76px;width:1696px;text-align:center;'
            f'font-family:{FONT_SANS};font-size:28px;font-weight:600;letter-spacing:0.26em;color:{palette["accent"]};">{_esc(eyebrow)}</div>',
            f'<div data-morph-id="accent-rule" style="position:absolute;left:896px;top:834px;width:128px;height:2px;background:{palette["accent"]};"></div>',
            f'<p style="position:absolute;left:220px;top:866px;width:1480px;margin:0;text-align:center;'
            f'font-family:{FONT_SANS};font-size:30px;line-height:1.45;color:{palette["text"]};">{_esc(subtitle)}</p>',
            f'<div style="position:absolute;left:112px;top:996px;width:1200px;font-family:{FONT_SANS};'
            f'font-size:24px;letter-spacing:0.12em;color:{palette["text_muted"]};">{_esc(caption)}</div>',
            f'<div style="position:absolute;right:112px;top:996px;width:160px;text-align:right;'
            f'font-family:{FONT_NUM};font-size:24px;font-weight:700;letter-spacing:0.14em;color:{palette["accent"]};">{page:02d} / {total:02d}</div>',
        ])
        return body, ["depth-bg", "depth-title", "depth-fg", "accent-rule"]

    def _render_kinetic_type_manifesto(
        spec: dict[str, Any],
        palette: dict[str, Any],
        page: int,
        total: int,
        deck_meta: dict[str, Any],
    ) -> tuple[str, list[str]]:
        title = str(spec.get("title") or "空间秩序 · 源自克制的光").strip()
        eyebrow = str(spec.get("eyebrow") or "KINETIC TYPOGRAPHY · 字符重组").strip()
        subtitle = str(spec.get("subtitle") or "当字符在画布间拆解重组，视觉叙事便有了呼吸与韵律。").strip()
        kpi_val = str(spec.get("metric") or "").strip()
        kpi_lbl = str(spec.get("metric_label") or "").strip()
        footer_text = str(spec.get("footer") or deck_meta.get("footer") or "当代空间光影提案").strip()
        headline_mid = str(spec.get("headline_morph_id") or "kinetic-headline").strip() or "kinetic-headline"
        align = str(spec.get("align") or "center").strip().lower()
        if align not in ("left", "center"):
            align = "center"
        title_px = int(spec.get("title_px") or (104 if len(title) <= 12 else 84))

        nodes: list[str] = [
            f'<div style="position:absolute;left:120px;top:148px;width:1680px;text-align:{align};'
            f'font-family:{FONT_SANS};font-size:28px;font-weight:700;letter-spacing:0.22em;color:{palette["accent"]};">{_esc(eyebrow)}</div>',
            f'<h1 class="slide-title" data-morph-id="{_esc_attr(headline_mid)}" '
            f'style="position:absolute;left:120px;top:312px;width:1680px;margin:0;text-align:{align};'
            f'font-family:{FONT_DISPLAY};font-size:{title_px}px;line-height:1.22;font-weight:700;'
            f'letter-spacing:0.06em;color:{palette["text"]};">{_esc(title)}</h1>',
            f'<div data-morph-id="accent-rule" style="position:absolute;left:{900 if align == "center" else 120}px;top:514px;'
            f'width:120px;height:3px;background:{palette["accent"]};"></div>',
            f'<p style="position:absolute;left:{260 if align == "center" else 120}px;top:562px;'
            f'width:{1400 if align == "center" else 1180}px;margin:0;text-align:{align};'
            f'font-family:{FONT_SANS};font-size:32px;line-height:1.58;color:{palette["text_secondary"]};">{_esc(subtitle)}</p>',
        ]

        if kpi_val:
            nodes.append(
                f'<div style="position:absolute;left:120px;top:736px;width:1680px;text-align:{align};">'
                f'<span data-morph-id="kinetic-kpi" style="font-family:{FONT_NUM};font-size:78px;font-weight:700;'
                f'letter-spacing:-0.02em;color:{palette["accent"]};">{_esc(kpi_val)}</span>'
                + (
                    f'<span style="font-family:{FONT_SANS};font-size:28px;margin-left:24px;color:{palette["text_muted"]};">'
                    f'&#8194;·&#8194;{_esc(kpi_lbl)}</span>'
                    if kpi_lbl
                    else ""
                )
                + "</div>"
            )

        nodes.append(_render_footer(palette=palette, footer_text=footer_text, page=page, total=total))
        anchors = [headline_mid, "accent-rule"] + (["kinetic-kpi"] if kpi_val else [])
        return "\n  ".join(nodes), anchors

    def _render_cinematic_split_lens(
        spec: dict[str, Any],
        palette: dict[str, Any],
        page: int,
        total: int,
        deck_meta: dict[str, Any],
    ) -> tuple[str, list[str]]:
        title = str(spec.get("title") or "光影构筑空间秩序").strip()
        eyebrow = str(spec.get("eyebrow") or "2.39:1 宽银幕分镜 · CINEMATIC LENS").strip()
        footer_text = str(spec.get("footer") or deck_meta.get("footer") or "2.39:1 建筑光影实景档案").strip()
        wide_img = str(spec.get("image") or spec.get("wide_image") or "").strip()
        detail_img = str(spec.get("detail_image") or "").strip()
        headline_mid = str(spec.get("headline_morph_id") or "kinetic-headline").strip() or "kinetic-headline"

        items = _normalize_items(
            spec.get("items"),
            defaults=[
                {"title": "2.39:1 宽幅视域", "body": "压低垂直噪点，以电影级水平光带引导视线穿行长廊", "meta": "01"},
                {"title": "32° 午后斜光", "body": "清水混凝土与镜面静水形成 6:1 柔和明暗阶梯", "meta": "02"},
            ],
            limit=2,
        )

        # 上部 2.39:1 宽银幕主画幅（1696 × 496）
        if wide_img:
            wide_node = (
                f'<img data-morph-id="lens-wide" src="{_esc_attr(wide_img)}" alt="电影宽银幕主镜头" '
                f'style="position:absolute;left:112px;top:148px;width:1696px;height:496px;object-fit:cover;"/>'
            )
        else:
            wide_node = (
                f'<div data-morph-id="lens-wide" style="position:absolute;left:112px;top:148px;width:1696px;height:496px;'
                f'background:{palette["fallback_gradient"]};border-top:1px solid {palette["hairline_strong"]};'
                f'border-bottom:1px solid {palette["hairline"]};"></div>'
            )

        # 右下错落副画幅特写（440 × 248，16:9 精致比例）
        if detail_img:
            detail_node = (
                f'<img data-morph-id="lens-detail" src="{_esc_attr(detail_img)}" alt="光影细部特写" '
                f'style="position:absolute;left:1368px;top:698px;width:440px;height:248px;object-fit:cover;"/>'
            )
        else:
            detail_node = (
                f'<div data-morph-id="lens-detail" style="position:absolute;left:1368px;top:698px;width:440px;height:248px;'
                f'background:{palette["surface_alt"]};border-top:2px solid {palette["accent"]};"></div>'
            )

        col_nodes: list[str] = []
        for idx, item in enumerate(items[:2]):
            cx = 720 + idx * 316
            col_nodes.append(
                f'<div style="position:absolute;left:{cx}px;top:704px;width:288px;height:236px;'
                f'border-top:1px solid {palette["hairline"]};padding-top:18px;box-sizing:border-box;">'
                f'<div style="font-family:{FONT_DISPLAY};font-size:30px;font-weight:700;color:{palette["text"]};">{_esc(item["title"])}</div>'
                f'<p style="font-family:{FONT_SANS};font-size:28px;line-height:1.45;margin:14px 0 0 0;color:{palette["text_secondary"]};">{_esc(item["body"])}</p>'
                f'</div>'
            )

        body = "\n  ".join([
            f'<div style="position:absolute;left:112px;top:74px;width:1100px;font-family:{FONT_SANS};'
            f'font-size:28px;font-weight:700;letter-spacing:0.18em;color:{palette["accent"]};white-space:nowrap;">{_esc(eyebrow)}</div>',
            f'<div data-morph-id="accent-rule" style="position:absolute;left:112px;top:124px;width:120px;height:2px;background:{palette["accent"]};"></div>',
            wide_node,
            f'<h1 class="slide-title" data-morph-id="{_esc_attr(headline_mid)}" '
            f'style="position:absolute;left:112px;top:698px;width:560px;margin:0;'
            f'font-family:{FONT_DISPLAY};font-size:58px;line-height:1.22;font-weight:700;color:{palette["text"]};">{_esc(title)}</h1>',
            *col_nodes,
            detail_node,
            _render_footer(palette=palette, footer_text=footer_text, page=page, total=total),
        ])
        return body, ["lens-wide", "lens-detail", headline_mid, "accent-rule"]

    def _render_macro_lens_zoom(
        spec: dict[str, Any],
        palette: dict[str, Any],
        page: int,
        total: int,
        deck_meta: dict[str, Any],
    ) -> tuple[str, list[str]]:
        title = str(spec.get("title") or "微距镜窗 · 细节即秩序").strip()
        eyebrow = str(spec.get("eyebrow") or "MACRO LENS ZOOM · 2K 原生镜窗推近").strip()
        footer_text = str(spec.get("footer") or deck_meta.get("footer") or "精密光学工程档案").strip()
        img_src = str(spec.get("image") or "").strip()
        lens_box = str(spec.get("lens") or "28,20,44,58").strip()
        hero_mid = str(spec.get("hero_morph_id") or "lens-hero").strip() or "lens-hero"
        metric = str(spec.get("metric") or "f / 1.4").strip()
        metric_label = str(spec.get("metric_label") or "非球面蓝宝石主镜片组").strip()
        items = _normalize_items(
            spec.get("items"),
            defaults=[
                {"title": "微米级镜筒公差", "body": "五轴 CNC 整块钛合金切削，杜绝长焦微位移", "meta": ""},
                {"title": "14 层纳米镀膜", "body": "逆光反射率压低至 0.15%，暗部层次完整保留", "meta": ""},
            ],
            limit=2,
        )

        if img_src:
            lens_node = (
                f'<img data-morph-id="{_esc_attr(hero_mid)}" data-yf-lens="{_esc_attr(lens_box)}" '
                f'src="{_esc_attr(img_src)}" alt="2K 原生镜窗微距特写" '
                f'style="position:absolute;left:108px;top:156px;width:960px;height:760px;object-fit:cover;"/>'
            )
        else:
            lens_node = (
                f'<div data-morph-id="{_esc_attr(hero_mid)}" '
                f'style="position:absolute;left:108px;top:156px;width:960px;height:760px;'
                f'background:{palette["fallback_gradient"]};border-top:2px solid {palette["accent"]};"></div>'
            )

        spec_nodes: list[str] = []
        for idx, it in enumerate(items[:2]):
            sy = 576 + idx * 172
            spec_nodes.append(
                f'<div style="position:absolute;left:1144px;top:{sy}px;width:668px;height:152px;'
                f'border-top:1px solid {palette["hairline"]};padding-top:20px;box-sizing:border-box;">'
                f'<div style="font-family:{FONT_DISPLAY};font-size:32px;font-weight:700;color:{palette["text"]};">{_esc(it["title"])}</div>'
                f'<p style="font-family:{FONT_SANS};font-size:28px;line-height:1.48;margin:10px 0 0 0;color:{palette["text_secondary"]};">{_esc(it["body"])}</p>'
                f'</div>'
            )

        body = "\n  ".join([
            lens_node,
            f'<div style="position:absolute;left:1144px;top:156px;width:668px;font-family:{FONT_SANS};'
            f'font-size:28px;font-weight:700;letter-spacing:0.16em;color:{palette["accent"]};white-space:nowrap;">{_esc(eyebrow)}</div>',
            f'<h1 class="slide-title" style="position:absolute;left:1144px;top:214px;width:668px;margin:0;'
            f'font-family:{FONT_DISPLAY};font-size:54px;line-height:1.22;font-weight:700;color:{palette["text"]};">{_esc(title)}</h1>',
            f'<div data-morph-id="accent-rule" style="position:absolute;left:1144px;top:360px;width:120px;height:3px;background:{palette["accent"]};"></div>',
            f'<div style="position:absolute;left:1144px;top:396px;width:668px;font-family:{FONT_NUM};'
            f'font-size:92px;line-height:1.0;font-weight:700;letter-spacing:-0.02em;color:{palette["accent"]};">{_esc(metric)}</div>',
            f'<div style="position:absolute;left:1144px;top:504px;width:668px;font-family:{FONT_SANS};'
            f'font-size:28px;color:{palette["text_muted"]};">{_esc(metric_label)}</div>',
            *spec_nodes,
            _render_footer(palette=palette, footer_text=footer_text, page=page, total=total),
        ])
        return body, [hero_mid, "accent-rule"]

    return {
        "depth-sandwich-hero": _render_depth_sandwich_hero,
        "kinetic-type-manifesto": _render_kinetic_type_manifesto,
        "cinematic-split-lens": _render_cinematic_split_lens,
        "macro-lens-zoom": _render_macro_lens_zoom,
    }
