"""yf-ppt v4.10.0 美术馆展陈 × B站/小红书画内多元 Morph 三配方（100% 纯标准库，兼容 python -S）。

新增 3 套高张力画内主体平滑配方（全色板自适应，21 套非 Tailwind 色板通用）：
- ink-vertical-cover：竖排书法海报封面 + 极细竖线 + 朱砂印 + 右幅透明羽化主画（data-morph-id="art-hero"）
- tri-screen-gallery：无框宋式三联屏风（3 幅等比 1:1 画屏 art-hero/art-2/art-3 + 顶底极细线 + 展签指标）
- moon-gate-medallion：圆形月洞门特写（data-yf-crop="circle"）+ 同心旋转天仪环（data-pptx-rot）+ 左下预告圆徽章
"""
from __future__ import annotations

from typing import Any

V410_RECIPE_CATALOG: dict[str, dict[str, Any]] = {
    "ink-vertical-cover": {
        "name": "ink-vertical-cover",
        "role": "cover",
        "default_palette": "xuan-paper",
        "morph_anchors": ["art-hero", "seal-main"],
        "description": "美术馆竖排海报封面：竖排衬线巨题 + 极细竖线 + 朱砂方印 + 右幅 940×940 透明羽化主画（原地缩移承接下页三联屏）",
        "requires_image": False,
    },
    "tri-screen-gallery": {
        "name": "tri-screen-gallery",
        "role": "gallery",
        "default_palette": "xuan-paper",
        "morph_anchors": ["art-hero", "art-2", "art-3", "seal-main"],
        "description": "无框宋式三联屏风：3 幅等比 1:1 画屏 + 顶底发丝细线 + 指标展签（支持下页画廊三选一聚焦与圆徽章缩略）",
        "requires_image": False,
    },
    "moon-gate-medallion": {
        "name": "moon-gate-medallion",
        "role": "detail",
        "default_palette": "cinema-dusk",
        "morph_anchors": ["art-2", "art-3", "lunar-ring", "moon-halo"],
        "description": "圆形月洞门特写：右侧 560px 圆形裁切主画 + 同心旋转天仪环（data-pptx-rot）+ 柔和月晕 + 左下预告圆徽章",
        "requires_image": False,
    },
}


def build_v410_renderers(h: dict[str, Any]) -> dict[str, Any]:
    """注入 scene_recipes 共享原语，构造 3 套 v4.10.0 展陈级画内 Morph 配方渲染器。"""
    _esc = h["_esc"]
    _esc_attr = h["_esc_attr"]
    _normalize_items = h["_normalize_items"]
    _render_footer = h["_render_footer"]
    FONT_DISPLAY = h["FONT_DISPLAY"]
    FONT_NUM = h["FONT_NUM"]
    FONT_SANS = h["FONT_SANS"]

    def _seal_svg(
        left: int,
        top: int,
        size: int,
        line1: str,
        line2: str,
        accent: str,
        *,
        morph_id: str | None = None,
    ) -> str:
        fs = 18 if size <= 48 else 20
        m = f' data-morph-id="{_esc_attr(morph_id)}"' if morph_id else ""
        return (
            f'<div{m} style="position:absolute;left:{left}px;top:{top}px;width:{size}px;height:{size}px;'
            f'border-radius:3px;background:{accent};overflow:hidden;">'
            f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 60 60" style="width:100%;height:100%;display:block;">'
            f'<rect x="3" y="3" width="54" height="54" rx="2" fill="none" stroke="#F7F1E5" stroke-width="1.6" stroke-opacity="0.72"/>'
            f'<text x="30" y="25" text-anchor="middle" fill="#FAF5EB" font-family="Noto Serif SC, serif" font-size="{fs}" font-weight="700">{_esc(line1)}</text>'
            f'<text x="30" y="48" text-anchor="middle" fill="#FAF5EB" font-family="Noto Serif SC, serif" font-size="{fs}" font-weight="700">{_esc(line2)}</text>'
            f"</svg></div>"
        )

    def _vertical_column(
        chars: str,
        *,
        left: int,
        top: int,
        font_px: int,
        step_y: int,
        color: str,
        weight: int = 700,
    ) -> str:
        box_w = round(font_px * 1.18)
        box_h = round(font_px * 1.16)
        parts: list[str] = []
        for idx, ch in enumerate(chars):
            parts.append(
                f'<div style="position:absolute;left:{left}px;top:{top + idx * step_y}px;'
                f'width:{box_w}px;height:{box_h}px;text-align:center;'
                f'font-family:{FONT_DISPLAY};font-size:{font_px}px;line-height:1.05;font-weight:{weight};'
                f'color:{color};">{_esc(ch)}</div>'
            )
        return "\n  ".join(parts)

    def _watermark_svg(ch: str, *, right: int, top: int, size: int, fill: str) -> str:
        return (
            f'<div style="position:absolute;right:{right}px;top:{top}px;width:{size}px;height:{size}px;pointer-events:none;">'
            f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 200 200" style="width:100%;height:100%;display:block;">'
            f'<text x="190" y="162" text-anchor="end" fill="{fill}" font-family="Noto Serif SC, serif" '
            f'font-size="168" font-weight="700">{_esc(ch)}</text>'
            f"</svg></div>"
        )

    def _render_ink_vertical_cover(
        spec: dict[str, Any],
        palette: dict[str, Any],
        page: int,
        total: int,
        deck_meta: dict[str, Any],
    ) -> tuple[str, list[str]]:
        raw_title = str(spec.get("title") or deck_meta.get("title") or "山水入城").strip()
        # 竖排巨题取前 4-5 字保持视觉黄金比例
        v_chars = raw_title.replace(" ", "")[:5] or "山水入城"
        subtitle = str(spec.get("subtitle") or deck_meta.get("subtitle") or "宋代留白 · 当代城景").strip()[:10]
        caption = str(spec.get("caption") or spec.get("eyebrow") or deck_meta.get("footer") or "东方空间营造研究院 · 2026 策展提案")
        seal_raw = str(spec.get("seal") or "山水营造").strip()
        s_l1, s_l2 = (seal_raw[:2] or "山水"), (seal_raw[2:4] or "营造")
        img_src = str(spec.get("image") or "").strip()
        hero_mid = str(spec.get("hero_morph_id") or "art-hero").strip() or "art-hero"

        if img_src:
            hero_node = (
                f'<img data-morph-id="{_esc_attr(hero_mid)}" src="{_esc_attr(img_src)}" alt="主视觉画幅" '
                f'style="position:absolute;left:890px;top:70px;width:940px;height:940px;object-fit:cover;pointer-events:none;"/>'
            )
        else:
            hero_node = (
                f'<div data-morph-id="{_esc_attr(hero_mid)}" '
                f'style="position:absolute;left:890px;top:70px;width:940px;height:940px;'
                f'background:{palette["fallback_gradient"]};border-radius:4px;"></div>'
            )

        step_y = 152 if len(v_chars) <= 4 else 128
        font_px = 124 if len(v_chars) <= 4 else 104
        body = "\n  ".join([
            hero_node,
            f'<div style="position:absolute;left:346px;top:156px;width:1px;height:640px;background:{palette["hairline"]};"></div>',
            _vertical_column(v_chars, left=176, top=148, font_px=font_px, step_y=step_y, color=palette["text"]),
            _vertical_column(subtitle, left=378, top=186, font_px=30, step_y=62, color=palette["text_secondary"], weight=500),
            _seal_svg(220, 792, 56, s_l1, s_l2, palette["accent"], morph_id="seal-main"),
            f'<div style="position:absolute;left:176px;top:920px;width:660px;font-family:{FONT_SANS};'
            f'font-size:28px;letter-spacing:0.12em;color:{palette["text_muted"]};white-space:nowrap;">{_esc(caption)}</div>',
        ])
        return body, [hero_mid, "seal-main"]

    def _render_tri_screen_gallery(
        spec: dict[str, Any],
        palette: dict[str, Any],
        page: int,
        total: int,
        deck_meta: dict[str, Any],
    ) -> tuple[str, list[str]]:
        title = str(spec.get("title") or "计白当黑，以三境重塑当代空间")
        eyebrow = str(spec.get("eyebrow") or "宋式三联屏风 · THREE REALMS")
        watermark = str(spec.get("watermark") or "壹")[:1]
        seal_raw = str(spec.get("seal") or "三境屏风").strip()
        s_l1, s_l2 = (seal_raw[:2] or "三境"), (seal_raw[2:4] or "屏风")
        footer_text = str(spec.get("footer") or deck_meta.get("footer") or "当代东方空间三境 · 实景与尺规提案")

        defaults = [
            {"tag": "屏一 · 观山", "value": "62%", "title": "公共开放留白", "body": "退建筑于林水，让风与天光入城", "morph_id": "art-hero"},
            {"tag": "屏二 · 听竹", "value": "15°", "title": "黛瓦挑檐借影", "body": "天然灰泥粉墙，承接四季疏竹影", "morph_id": "art-2"},
            {"tag": "屏三 · 映月", "value": "2700K", "title": "宋夜暖月照度", "body": "压低城市泛光，唯留静水飞檐月色", "morph_id": "art-3"},
        ]
        raw_panels = spec.get("panels") if isinstance(spec.get("panels"), list) else spec.get("items")
        panels: list[dict[str, Any]] = []
        if isinstance(raw_panels, list) and raw_panels:
            for idx, entry in enumerate(raw_panels[:3]):
                d = defaults[idx] if idx < len(defaults) else defaults[-1]
                if isinstance(entry, dict):
                    panels.append({
                        "tag": str(entry.get("tag") or d["tag"]),
                        "value": str(entry.get("value") or entry.get("meta") or d["value"]),
                        "title": str(entry.get("title") or entry.get("label") or d["title"]),
                        "body": str(entry.get("body") or entry.get("desc") or d["body"]),
                        "image": str(entry.get("image") or "").strip(),
                        "morph_id": str(entry.get("morph_id") or d["morph_id"]),
                    })
                else:
                    panels.append({**d, "title": str(entry), "image": ""})
        while len(panels) < 3:
            panels.append({**defaults[len(panels)], "image": ""})

        wm_fill = "rgba(242,238,231,0.08)" if palette.get("is_dark") else "rgba(31,27,23,0.09)"
        panel_nodes: list[str] = []
        anchors: list[str] = []
        xs = (108, 720, 1332)
        for idx, pdata in enumerate(panels[:3]):
            px0 = xs[idx]
            mid = pdata["morph_id"]
            anchors.append(mid)
            panel_nodes.append(
                f'<div style="position:absolute;left:{px0}px;top:226px;width:480px;height:734px;'
                f'border-top:2px solid {palette["hairline_strong"]};border-bottom:1px solid {palette["hairline"]};">'
                f'<div style="position:absolute;left:0px;top:514px;width:230px;font-family:{FONT_DISPLAY};'
                f'font-size:28px;font-weight:700;color:{palette["accent"]};">{_esc(pdata["tag"])}</div>'
                f'<div style="position:absolute;right:0px;top:504px;width:230px;text-align:right;'
                f'font-family:{FONT_NUM};font-size:44px;font-weight:700;line-height:1.05;color:{palette["text"]};">{_esc(pdata["value"])}</div>'
                f'<div style="position:absolute;left:0px;top:568px;width:480px;height:1px;background:{palette["hairline"]};"></div>'
                f'<div style="position:absolute;left:0px;top:586px;width:480px;font-family:{FONT_DISPLAY};'
                f'font-size:30px;font-weight:700;color:{palette["text"]};">{_esc(pdata["title"])}</div>'
                f'<p style="position:absolute;left:0px;top:636px;width:480px;margin:0;font-family:{FONT_SANS};'
                f'font-size:28px;line-height:1.45;color:{palette["text_secondary"]};">{_esc(pdata["body"])}</p>'
                f'</div>'
            )
            if pdata["image"]:
                panel_nodes.append(
                    f'<img data-morph-id="{_esc_attr(mid)}" src="{_esc_attr(pdata["image"])}" alt="{_esc_attr(pdata["tag"])}" '
                    f'style="position:absolute;left:{px0}px;top:244px;width:480px;height:480px;object-fit:cover;"/>'
                )
            else:
                panel_nodes.append(
                    f'<div data-morph-id="{_esc_attr(mid)}" '
                    f'style="position:absolute;left:{px0}px;top:244px;width:480px;height:480px;'
                    f'background:{palette["fallback_gradient"]};"></div>'
                )

        anchors.append("seal-main")
        body = "\n  ".join([
            _watermark_svg(watermark, right=98, top=32, size=188, fill=wm_fill),
            _seal_svg(108, 62, 46, s_l1, s_l2, palette["accent"], morph_id="seal-main"),
            f'<div style="position:absolute;left:174px;top:68px;width:960px;font-family:{FONT_SANS};'
            f'font-size:28px;font-weight:600;letter-spacing:0.14em;color:{palette["text_muted"]};white-space:nowrap;">{_esc(eyebrow)}</div>',
            f'<h1 class="slide-title" style="position:absolute;left:108px;top:128px;width:1420px;margin:0;'
            f'font-family:{FONT_DISPLAY};font-size:56px;line-height:1.18;font-weight:700;color:{palette["text"]};">{_esc(title)}</h1>',
            *panel_nodes,
            _render_footer(palette=palette, footer_text=footer_text, page=page, total=total),
        ])
        return body, anchors

    def _render_moon_gate_medallion(
        spec: dict[str, Any],
        palette: dict[str, Any],
        page: int,
        total: int,
        deck_meta: dict[str, Any],
    ) -> tuple[str, list[str]]:
        title = str(spec.get("title") or "粉墙为纸，竹影作画")
        eyebrow = str(spec.get("eyebrow") or "屏二 · 园林月洞门 · MOON-GATE CRAFT")
        watermark = str(spec.get("watermark") or "贰")[:1]
        caption = str(spec.get("caption") or "示范水院实景 · 灰泥粉墙 × 疏竹倒影")
        footer_text = str(spec.get("footer") or deck_meta.get("footer") or "当代空间营造档案")
        ring_rot = int(spec.get("ring_rot", 75))
        hero_mid = str(spec.get("hero_morph_id") or "art-2").strip() or "art-2"
        next_mid = str(spec.get("next_morph_id") or "art-3").strip() or "art-3"
        img_src = str(spec.get("image") or "").strip()
        halo_src = str(spec.get("halo_image") or "").strip()
        ring_src = str(spec.get("ring_image") or "").strip()
        next_img = str(spec.get("next_image") or "").strip()
        next_label = str(spec.get("next_label") or "下篇 · 映月夜境")
        next_sub = str(spec.get("next_sub") or "2700K 静水与暗夜保护")

        items = _normalize_items(
            spec.get("items"),
            defaults=[
                {"title": "天然暖灰泥", "body": "微颗粒稻草灰泥，还原宣纸般温润漫反射", "meta": ""},
                {"title": "15° 深挑黛瓦", "body": "精准测算日影角度，竹影随四时缓缓游移", "meta": ""},
                {"title": "3cm 黑石静水", "body": "极低用水营造无边镜面，天光云影尽入庭院", "meta": ""},
            ],
            limit=3,
        )
        craft_nodes: list[str] = []
        for i, item in enumerate(items):
            cy = 438 + i * 116
            bt = f"border-top:1px solid {palette['hairline']};" if i > 0 else ""
            craft_nodes.append(
                f'<div style="position:absolute;left:116px;top:{cy}px;width:740px;height:106px;{bt}padding-top:12px;box-sizing:border-box;">'
                f'<div style="font-family:{FONT_DISPLAY};font-size:30px;font-weight:700;color:{palette["accent"]};">{_esc(item["title"])}</div>'
                f'<div style="font-family:{FONT_SANS};font-size:28px;margin-top:6px;color:{palette["text_secondary"]};">{_esc(item["body"])}</div>'
                f'</div>'
            )

        wm_fill = "rgba(242,238,231,0.06)" if palette.get("is_dark") else "rgba(31,27,23,0.08)"
        halo_node = (
            f'<img data-morph-id="moon-halo" src="{_esc_attr(halo_src)}" alt="柔和月华" '
            f'style="position:absolute;left:1080px;top:230px;width:660px;height:660px;pointer-events:none;"/>'
            if halo_src
            else f'<div data-morph-id="moon-halo" style="position:absolute;left:1080px;top:230px;width:660px;height:660px;'
                 f'border-radius:50%;background:radial-gradient(circle, rgba(212,175,114,0.22) 0%, rgba(212,175,114,0) 70%);pointer-events:none;"></div>'
        )
        ring_node = (
            f'<img data-morph-id="lunar-ring" data-pptx-rot="{ring_rot}" src="{_esc_attr(ring_src)}" alt="旋动天仪环" '
            f'style="position:absolute;left:1076px;top:226px;width:668px;height:668px;pointer-events:none;"/>'
            if ring_src
            else f'<div data-morph-id="lunar-ring" data-pptx-rot="{ring_rot}" '
                 f'style="position:absolute;left:1076px;top:226px;width:668px;height:668px;border-radius:50%;'
                 f'border:2px solid {palette["hairline_strong"]};box-sizing:border-box;pointer-events:none;"></div>'
        )
        hero_circle = (
            f'<img data-morph-id="{_esc_attr(hero_mid)}" data-yf-crop="circle" src="{_esc_attr(img_src)}" alt="圆形月洞门主画" '
            f'style="position:absolute;left:1130px;top:280px;width:560px;height:560px;object-fit:cover;"/>'
            if img_src
            else f'<div data-morph-id="{_esc_attr(hero_mid)}" '
                 f'style="position:absolute;left:1130px;top:280px;width:560px;height:560px;border-radius:50%;'
                 f'background:{palette["fallback_gradient"]};"></div>'
        )
        next_circle = (
            f'<img data-morph-id="{_esc_attr(next_mid)}" data-yf-crop="circle" src="{_esc_attr(next_img)}" alt="下篇预告" '
            f'style="position:absolute;left:124px;top:812px;width:120px;height:120px;object-fit:cover;"/>'
            if next_img
            else f'<div data-morph-id="{_esc_attr(next_mid)}" '
                 f'style="position:absolute;left:124px;top:812px;width:120px;height:120px;border-radius:50%;'
                 f'background:{palette["surface_alt"]};"></div>'
        )

        body = "\n  ".join([
            _watermark_svg(watermark, right=76, top=18, size=188, fill=wm_fill),
            f'<div style="position:absolute;left:116px;top:116px;width:740px;font-family:{FONT_SANS};'
            f'font-size:28px;font-weight:700;letter-spacing:0.16em;color:{palette["accent"]};">{_esc(eyebrow)}</div>',
            f'<h1 class="slide-title" style="position:absolute;left:116px;top:180px;width:760px;margin:0;'
            f'font-family:{FONT_DISPLAY};font-size:68px;line-height:1.18;font-weight:700;color:{palette["text"]};">{_esc(title)}</h1>',
            f'<div style="position:absolute;left:116px;top:384px;width:160px;height:2px;background:{palette["accent"]};"></div>',
            *craft_nodes,
            f'<div style="position:absolute;left:116px;top:804px;width:136px;height:136px;border-radius:50%;'
            f'border:1px solid {palette["hairline_strong"]};box-sizing:border-box;pointer-events:none;"></div>',
            next_circle,
            f'<div style="position:absolute;left:278px;top:834px;width:420px;font-family:{FONT_DISPLAY};'
            f'font-size:28px;font-weight:700;color:{palette["accent"]};">{_esc(next_label)}</div>',
            f'<div style="position:absolute;left:278px;top:878px;width:460px;font-family:{FONT_SANS};'
            f'font-size:28px;color:{palette["text_muted"]};">{_esc(next_sub)}</div>',
            halo_node,
            ring_node,
            hero_circle,
            f'<div style="position:absolute;left:1080px;top:920px;width:660px;text-align:center;'
            f'font-family:{FONT_DISPLAY};font-size:28px;color:{palette["text_secondary"]};">{_esc(caption)}</div>',
            _render_footer(palette=palette, footer_text=footer_text, page=page, total=total),
        ])
        return body, [hero_mid, next_mid, "lunar-ring", "moon-halo"]

    return {
        "ink-vertical-cover": _render_ink_vertical_cover,
        "tri-screen-gallery": _render_tri_screen_gallery,
        "moon-gate-medallion": _render_moon_gate_medallion,
    }
