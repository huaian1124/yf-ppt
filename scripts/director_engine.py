#!/usr/bin/env python3
"""yf-ppt v4.12.0 电影导演级一键全自动编舞与素材溶图引擎（顶层 100% 纯标准库，兼容 python -S）。

只需提供极简 `brief.json`（主题、4 套导演风格之一、精炼观点与可选原始图目录/零图自动走 procedural_art），
无需手写一行业务 HTML，自动完成：
1. 零接缝素材预处理（串联 ink_blend.py 前景剪影 subject-cutout / 暗夜羽化 dark-feather / 宣纸抽墨 paper-strip /
   等比 1:1 展屏裁切 / 与主色调同色的可旋转天仪金环与柔和月晕）；
2. 原生 2K 镜窗推拉变焦（Slide 2 宽银幕全景 → Slide 3 同一 2K 图 <a:srcRect> 60fps 镜头推近特写）；
3. 「动-静-动-静」零重复波浪分镜编舞（3 层景深 → 2K 原生镜窗推近 → 0 黑闪纯光学淡入 → 画廊三选一聚焦 →
   至多 1 次 2–4 字极克制短词平滑 → 旋环+三栏无框终评 → 0 黑闪静谧收官）。
"""
from __future__ import annotations

import argparse
import html
import json
from pathlib import Path
import sys
from typing import Any

SCHEMA_VERSION = "yf-director/v1"

FONT_SERIF = "'Noto Serif SC', 'Songti SC', serif"
FONT_SANS = "'Noto Sans SC', 'Microsoft YaHei', sans-serif"
FONT_NUM = "'Bahnschrift', 'Noto Sans SC', sans-serif"

DIRECTOR_STYLES: dict[str, dict[str, Any]] = {
    "flagship-launch": {
        "name": "flagship-launch",
        "label": "旗舰硬件发布会（黑银弧光 × 极简银白）",
        "dark_palette": "obsidian-silver",
        "light_palette": "apple-mist",
        "bg_dark": "#0E1013",
        "bg_light": "#F6F7F9",
        "ink_light": "#F4F5F7",
        "ink_light_sec": "#B6BDC9",
        "ink_light_muted": "#8E97A6",
        "ink_dark": "#16191F",
        "ink_dark_sec": "#4C5361",
        "ink_dark_muted": "#5E6675",
        "accent_dark": "#D4AF72",
        "accent_light": "#2C5E9E",
        "highlight_bg_light": "#E9EEF5",
        "highlight_bg_dark": "#191E26",
        "art_style": "liquid-metal",
        "finale_mode": "dark-feather",
    },
    "cinema-dark": {
        "name": "cinema-dark",
        "label": "电影光影建筑（哑光炭灰 × 银雾澄光）",
        "dark_palette": "matte-graphite",
        "light_palette": "apple-mist",
        "bg_dark": "#141414",
        "bg_light": "#F6F7F9",
        "ink_light": "#F5F5F7",
        "ink_light_sec": "#C2C5CC",
        "ink_light_muted": "#989CA6",
        "ink_dark": "#16191F",
        "ink_dark_sec": "#4C5361",
        "ink_dark_muted": "#5E6675",
        "accent_dark": "#D4AF72",
        "accent_light": "#2C5E9E",
        "highlight_bg_light": "#E9EEF5",
        "highlight_bg_dark": "#1D1F24",
        "art_style": "edge-aurora",
        "finale_mode": "dark-feather",
    },
    "ink-museum": {
        "name": "ink-museum",
        "label": "美术馆东方水墨（暖宣墨韵 × 深松烟夜）",
        "dark_palette": "cinema-dusk",
        "light_palette": "xuan-paper",
        "bg_dark": "#161A1D",
        "bg_light": "#EFE8D6",
        "ink_light": "#F2EDE2",
        "ink_light_sec": "#C8C3B8",
        "ink_light_muted": "#A29D93",
        "ink_dark": "#181614",
        "ink_dark_sec": "#4A443C",
        "ink_dark_muted": "#5E574E",
        "accent_dark": "#D4AF72",
        "accent_light": "#A62E24",
        "highlight_bg_light": "#EAE1D0",
        "highlight_bg_dark": "#1E242B",
        "art_style": "clay-totem",
        "finale_mode": "paper-strip",
    },
    "executive-editorial": {
        "name": "executive-editorial",
        "label": "五百强高管策展（深海蓝 × 极简冰白）",
        "dark_palette": "cinema-dusk",
        "light_palette": "executive-navy",
        "bg_dark": "#111827",
        "bg_light": "#FAFBFD",
        "ink_light": "#F3F6FA",
        "ink_light_sec": "#B8C4D4",
        "ink_light_muted": "#8E9DB2",
        "ink_dark": "#0F1F38",
        "ink_dark_sec": "#3B4D66",
        "ink_dark_muted": "#4E6078",
        "accent_dark": "#D4AF72",
        "accent_light": "#0B4F8A",
        "highlight_bg_light": "#EBF2FA",
        "highlight_bg_dark": "#192338",
        "art_style": "precision-grid",
        "finale_mode": "dark-feather",
    },
}


def list_director_styles() -> list[dict[str, Any]]:
    """返回全部内置电影导演风格预设元数据（纯标准库，兼容 python -S）。"""
    return [
        {
            "name": v["name"],
            "label": v["label"],
            "dark_palette": v["dark_palette"],
            "light_palette": v["light_palette"],
            "art_style": v["art_style"],
        }
        for v in DIRECTOR_STYLES.values()
    ]


def _esc(val: Any) -> str:
    return html.escape(str(val if val is not None else ""), quote=False)


def _esc_attr(val: Any) -> str:
    return html.escape(str(val if val is not None else ""), quote=True)


def _wrap_slide(
    page: int,
    bg: str,
    color: str,
    body: str,
    *,
    dark: bool,
    transition: str,
    transition_dur: int | None = None,
) -> str:
    payload: dict[str, Any] = {
        "slide_number": page,
        "slide_id": f"dir-s{page:02d}",
        "bg": bg,
        "polarity": "dark" if dark else "light",
        "transition": transition,
    }
    if transition_dur is not None:
        payload["transition_dur"] = int(transition_dur)
    return (
        f"<!-- slide: {json.dumps(payload, ensure_ascii=False)} -->\n"
        f'<div class="cn-canvas" data-slide-id="dir-s{page:02d}" '
        f'style="position:relative;width:1920px;height:1080px;overflow:hidden;'
        f'background:{bg};color:{color};font-family:{FONT_SANS};">\n'
        f"{body}\n"
        f"</div>\n"
    )


def _footer(caption: str, page: int, total: int, st: dict[str, Any], *, dark: bool) -> str:
    txt_c = st["ink_light_muted"] if dark else st["ink_dark_muted"]
    num_c = st["accent_dark"] if dark else st["accent_light"]
    return (
        f'<div style="position:absolute;left:112px;top:1002px;width:1360px;font-family:{FONT_SANS};'
        f'font-size:22px;line-height:1.25;color:{txt_c};white-space:nowrap;">{_esc(caption)}</div>'
        f'<div style="position:absolute;right:112px;top:1002px;width:160px;text-align:right;'
        f'font-family:{FONT_NUM};font-size:22px;font-weight:700;letter-spacing:0.12em;color:{num_c};">'
        f"{page:02d} / {total:02d}</div>"
    )


def _resolve_media_path(raw: Any, media_dir: Path | None) -> Path | None:
    if not raw:
        return None
    p = Path(str(raw))
    if p.is_file():
        return p.resolve()
    if media_dir is not None:
        cand = (media_dir / str(raw)).resolve()
        if cand.is_file():
            return cand
    return None


def _prepare_assets(
    assets_dir: Path,
    st: dict[str, Any],
    brief: dict[str, Any],
    media_dir: Path | None = None,
) -> dict[str, str]:
    """准备全套零接缝 2K 素材（存在原图则自动溶边/分层；零原图则走 procedural_art 程序化大师视觉）。"""
    assets_dir.mkdir(parents=True, exist_ok=True)
    media = brief.get("media") if isinstance(brief.get("media"), dict) else {}

    hero_src = _resolve_media_path(media.get("hero"), media_dir)
    wide_src = _resolve_media_path(media.get("wide"), media_dir) or hero_src
    light_src = _resolve_media_path(media.get("light") or media.get("gallery"), media_dir) or wide_src
    finale_src = _resolve_media_path(media.get("finale"), media_dir) or hero_src

    # 自动扫描 media_dir 补位
    if media_dir is not None and media_dir.is_dir() and hero_src is None:
        imgs = sorted(
            p for p in media_dir.iterdir()
            if p.is_file() and p.suffix.lower() in (".jpg", ".jpeg", ".png", ".webp")
        )
        if imgs:
            hero_src = imgs[0]
            wide_src = imgs[1] if len(imgs) > 1 else imgs[0]
            light_src = imgs[2] if len(imgs) > 2 else wide_src
            finale_src = imgs[-1]

    scripts_dir = str(Path(__file__).resolve().parent)
    if scripts_dir not in sys.path:
        sys.path.insert(0, scripts_dir)

    out_map: dict[str, str] = {}
    has_pil = False
    try:
        from PIL import Image, ImageOps
        import ink_blend as ib
        has_pil = True
    except ImportError:
        Image = ImageOps = ib = None  # type: ignore[assignment]

    if has_pil and hero_src is not None:
        def _fit_save(src: Path, name: str, size: tuple[int, int], centering: tuple[float, float] = (0.5, 0.5)) -> Path:
            dst = assets_dir / name
            with Image.open(src) as im:
                fitted = ImageOps.fit(im.convert("RGB"), size, method=Image.Resampling.LANCZOS, centering=centering)
                fitted.save(dst, "JPEG", quality=94, optimize=True, progressive=True)
            return dst

        hero_2k = _fit_save(hero_src, "dir-hero-2k.jpg", (2560, 1440), (0.5, 0.5))
        wide_2k = _fit_save(wide_src or hero_src, "dir-wide-2k.jpg", (2560, 1440), (0.5, 0.5))
        _fit_save(light_src or wide_src or hero_src, "dir-light-2k.jpg", (2560, 1440), (0.5, 0.5))
        out_map["hero_bg"] = "assets/dir-hero-2k.jpg"
        out_map["wide_2k"] = "assets/dir-wide-2k.jpg"
        out_map["light_2k"] = "assets/dir-light-2k.jpg"

        # 前景剪影分层（3 层字图穿插景深）
        fg_dst = assets_dir / "dir-hero-fg.png"
        ib.extract_subject_cutout(
            hero_2k,
            fg_dst,
            dist_lo=12.0,
            dist_hi=34.0,
            top_clear_ratio=0.30,
            pad_l=64,
            pad_r=64,
            pad_b=18,
        )
        out_map["hero_fg"] = "assets/dir-hero-fg.png"

        # 3 幅严格 1:1 展厅方图（供画廊三选一与圆形徽章 Morph）
        _fit_save(wide_src or hero_src, "dir-sq-1.jpg", (1024, 1024), (0.5, 0.5))
        _fit_save(light_src or wide_src or hero_src, "dir-sq-2.jpg", (1024, 1024), (0.5, 0.5))
        _fit_save(hero_src, "dir-sq-3.jpg", (1024, 1024), (0.5, 0.62))
        out_map["sq_1"] = "assets/dir-sq-1.jpg"
        out_map["sq_2"] = "assets/dir-sq-2.jpg"
        out_map["sq_3"] = "assets/dir-sq-3.jpg"

        # 收官溶边图（暗底用 dark-feather，浅底用 paper-strip，零矩形接缝）
        fin_raw = _fit_save(finale_src or hero_src, "dir-finale-raw.jpg", (1280, 720), (0.65, 0.62))
        fin_dst = assets_dir / "dir-finale-blend.png"
        if st["finale_mode"] == "paper-strip":
            ib.blend_paper_strip(fin_raw, fin_dst, pad_l=220, pad_r=48, pad_t=180, pad_b=36)
        else:
            ib.blend_dark_feather(fin_raw, fin_dst, pad_l=220, pad_r=48, pad_t=180, pad_b=40)
        out_map["finale_img"] = "assets/dir-finale-blend.png"

        # 色板联动天仪金环与柔光晕
        ib.generate_celestial_ring(
            assets_dir / "dir-orbit-ring.png",
            size=800,
            accent_hex=st["accent_dark"],
            sweep_deg=275.0,
            stroke_px=5,
        )
        ib.generate_soft_halo(
            assets_dir / "dir-soft-halo.png",
            size=640,
            core_hex="#F5E8CE",
            halo_hex=st["accent_dark"],
            core_ratio=0.22,
        )
        out_map["orbit_ring"] = "assets/dir-orbit-ring.png"
        out_map["soft_halo"] = "assets/dir-soft-halo.png"
    else:
        # 零外部图片/无 Pillow 退路：100% 纯标准库 procedural_art.py 矢量 SVG 主视觉（python -S 可完整运行！）
        import procedural_art as pa

        svg_dark = pa.generate_art_svg(
            style=st["art_style"],
            palette=st["dark_palette"],
            quiet_side="none",
            seed=42,
        )
        (assets_dir / "dir-hero-art.svg").write_text(svg_dark, encoding="utf-8", newline="\n")
        svg_light = pa.generate_art_svg(
            style="precision-grid",
            palette=st["light_palette"],
            quiet_side="left",
            seed=77,
        )
        (assets_dir / "dir-light-art.svg").write_text(svg_light, encoding="utf-8", newline="\n")
        out_map["hero_bg"] = "assets/dir-hero-art.svg"
        out_map["wide_2k"] = "assets/dir-hero-art.svg"
        out_map["light_2k"] = "assets/dir-light-art.svg"
        out_map["sq_1"] = "assets/dir-hero-art.svg"
        out_map["sq_2"] = "assets/dir-light-art.svg"
        out_map["sq_3"] = "assets/dir-hero-art.svg"
        out_map["finale_img"] = "assets/dir-hero-art.svg"

    return out_map


def direct_deck(
    target_dir: str | Path,
    brief: dict[str, Any],
    *,
    media_dir: str | Path | None = None,
    style: str | None = None,
    overwrite: bool = False,
) -> dict[str, Any]:
    """依据极简 brief.json 零手写生成电影级 8 页演示工程（含素材溶边、2K 原生镜窗推进与动-静波浪编舞）。"""
    out_dir = Path(target_dir)
    manifest_path = out_dir / "yf-deck.json"
    if manifest_path.exists() and not overwrite:
        raise FileExistsError(f"目标目录已存在 yf-deck.json，如需覆盖请传 overwrite=True: {manifest_path}")

    safe_brief = brief if isinstance(brief, dict) else {}
    style_key = str(style or safe_brief.get("style") or "flagship-launch").strip().lower()
    if style_key not in DIRECTOR_STYLES:
        valid = ", ".join(sorted(DIRECTOR_STYLES))
        raise ValueError(f"未知导演风格 {style_key!r}，可选: {valid}")
    st = DIRECTOR_STYLES[style_key]

    m_dir = Path(media_dir) if media_dir is not None else None
    assets_dir = out_dir / "web" / "assets"
    slides_dir = out_dir / "web" / "slides"
    slides_dir.mkdir(parents=True, exist_ok=True)
    asset_map = _prepare_assets(assets_dir, st, safe_brief, m_dir)

    title = str(safe_brief.get("title") or "极境光学").strip()
    subtitle = str(safe_brief.get("subtitle") or "2026 旗舰精密光学系统与极简工业美学发布").strip()
    eyebrow = str(safe_brief.get("eyebrow") or "FLAGSHIP LAUNCH MONOGRAPH · 2026").strip()
    org = str(safe_brief.get("org") or safe_brief.get("footer") or "极境光学实验室 · 2026 年度发布").strip()

    # 解析业务文案槽位（提供高审美品位默认兜底，用户仅需填自己关心的数据即可）
    s2_cfg = safe_brief.get("wide_lens") if isinstance(safe_brief.get("wide_lens"), dict) else {}
    s3_cfg = safe_brief.get("macro_zoom") if isinstance(safe_brief.get("macro_zoom"), dict) else {}
    s4_cfg = safe_brief.get("triptych") if isinstance(safe_brief.get("triptych"), dict) else {}
    s5_cfg = safe_brief.get("focus") if isinstance(safe_brief.get("focus"), dict) else {}
    s6_cfg = safe_brief.get("chart_slide") if isinstance(safe_brief.get("chart_slide"), dict) else {}
    s7_cfg = safe_brief.get("benchmark") if isinstance(safe_brief.get("benchmark"), dict) else {}
    s8_cfg = safe_brief.get("closing") if isinstance(safe_brief.get("closing"), dict) else {}

    total = 8
    slides_html: list[str] = []
    slides_meta: list[dict[str, Any]] = []

    bg_d = st["bg_dark"]
    bg_l = st["bg_light"]
    ink_l = st["ink_light"]
    ink_ls = st["ink_light_sec"]
    ink_lm = st["ink_light_muted"]
    ink_d = st["ink_dark"]
    ink_ds = st["ink_dark_sec"]
    ink_dm = st["ink_dark_muted"]
    acc_d = st["accent_dark"]
    acc_l = st["accent_light"]

    # ------------------------------------------------------------------
    # S1: 字图穿插 3 层视差景深封面（Z0 2K 远景 + Z1 180px 可编辑巨字 + Z2 前景主体剪影；副标题居纯黑负空间零压亮环）
    # ------------------------------------------------------------------
    s1_title_px = 176 if len(title) <= 5 else (140 if len(title) <= 8 else 108)
    s1_parts = [
        f'<img data-morph-id="depth-bg" src="{_esc_attr(asset_map["hero_bg"])}" alt="封面主视觉" '
        f'style="position:absolute;left:0px;top:0px;width:1920px;height:1080px;object-fit:cover;pointer-events:none;"/>',
        '<div style="position:absolute;left:0px;top:0px;width:1920px;height:520px;'
        'background:linear-gradient(180deg, rgba(14,16,19,0.90) 0%, rgba(14,16,19,0.56) 62%, rgba(14,16,19,0) 100%);pointer-events:none;"></div>',
        f'<h1 class="slide-title" data-morph-id="depth-title" '
        f'style="position:absolute;left:96px;top:156px;width:1728px;margin:0;text-align:center;'
        f'font-family:{FONT_SERIF};font-size:{s1_title_px}px;line-height:1.06;font-weight:700;'
        f'letter-spacing:0.14em;color:{ink_l};">{_esc(title)}</h1>',
    ]
    if asset_map.get("hero_fg"):
        s1_parts.append(
            f'<img data-morph-id="depth-fg" src="{_esc_attr(asset_map["hero_fg"])}" alt="前景主体剪影" '
            f'style="position:absolute;left:0px;top:0px;width:1920px;height:1080px;object-fit:cover;pointer-events:none;"/>'
        )
    s1_parts.extend([
        '<div style="position:absolute;left:0px;top:920px;width:1920px;height:160px;'
        'background:linear-gradient(0deg, rgba(14,16,19,0.92) 0%, rgba(14,16,19,0.45) 55%, rgba(14,16,19,0) 100%);pointer-events:none;"></div>',
        f'<div style="position:absolute;left:112px;top:68px;width:1696px;text-align:center;'
        f'font-family:{FONT_SANS};font-size:28px;font-weight:600;letter-spacing:0.24em;color:{acc_d};">{_esc(eyebrow)}</div>',
        f'<div data-morph-id="accent-rule" style="position:absolute;left:896px;top:372px;width:128px;height:2px;background:{acc_d};"></div>',
        f'<p style="position:absolute;left:220px;top:398px;width:1480px;margin:0;text-align:center;'
        f'font-family:{FONT_SANS};font-size:30px;line-height:1.45;color:{ink_l};">{_esc(subtitle)}</p>',
        _footer(org, 1, total, st, dark=True),
    ])
    slides_html.append(_wrap_slide(1, bg_d, ink_l, "\n  ".join(s1_parts), dark=True, transition="none"))
    slides_meta.append({
        "slide_number": 1,
        "id": "dir-s01",
        "file": "web/slides/s01.html",
        "role": "cover",
        "palette": st["dark_palette"],
        "bg": bg_d,
        "transition": "none",
        "morph_anchors": ["depth-bg", "depth-title", "accent-rule"] + (["depth-fg"] if asset_map.get("hero_fg") else []),
        "title": title,
        "notes": "字图穿插 3 层景深封面：副标题稳居主标与主体之间的纯黑净空区，零压高光。",
    })

    # ------------------------------------------------------------------
    # S2: [手法 1：2.39:1 宽银幕全景（带 data-yf-lens="0,16,100,68" 为下页 2K 镜窗推进埋伏，底部三区严格基线对齐零硬边贴图！）]
    # ------------------------------------------------------------------
    s2_title = str(s2_cfg.get("title") or "整块钛金重构光学架构")
    s2_sub = str(s2_cfg.get("subtitle") or "将 11 枚蓝宝石镜片浓缩于 42mm 极简镜筒之中")
    s2_eyebrow = str(s2_cfg.get("eyebrow") or "CHAPTER 01 · 2.39:1 全景镜头架构")
    s2_m1 = s2_cfg.get("metric1") if isinstance(s2_cfg.get("metric1"), dict) else {"value": "11 片 9 组", "label": "全非球面光学设计", "desc": "边缘畸变低于 0.08%，全开即达巅峰锐度"}
    s2_m2 = s2_cfg.get("metric2") if isinstance(s2_cfg.get("metric2"), dict) else {"value": "380 g", "label": "航空级五轴钛合金", "desc": "较传统黄铜镜身减重 34%，重心丝滑贴手"}
    s2_wide_lens = str(s2_cfg.get("lens") or "0,16,100,68")
    s2_parts = [
        f'<div style="position:absolute;left:112px;top:64px;width:1100px;font-family:{FONT_SANS};'
        f'font-size:28px;font-weight:700;letter-spacing:0.18em;color:{acc_d};white-space:nowrap;">{_esc(s2_eyebrow)}</div>',
        f'<div data-morph-id="accent-rule" style="position:absolute;left:112px;top:112px;width:128px;height:2px;background:{acc_d};"></div>',
        # 与 S3 共享同一 2K 原图 dir-wide-2k.jpg + data-morph-id="lens-hero"，S2 全景宽幅 → S3 原生 <a:srcRect> 推镜特写！
        f'<img data-morph-id="lens-hero" data-yf-lens="{_esc_attr(s2_wide_lens)}" src="{_esc_attr(asset_map["wide_2k"])}" alt="2K 光学全景宽银幕" '
        f'style="position:absolute;left:112px;top:144px;width:1696px;height:496px;object-fit:cover;"/>',
        f'<div style="position:absolute;left:112px;top:678px;width:656px;height:258px;'
        f'border-top:1px solid rgba(245,245,247,0.22);padding-top:26px;box-sizing:border-box;">'
        f'<h1 class="slide-title" style="margin:0;font-family:{FONT_SERIF};font-size:52px;line-height:1.22;font-weight:700;color:{ink_l};">{_esc(s2_title)}</h1>'
        f'<div style="margin-top:24px;font-family:{FONT_SANS};font-size:28px;line-height:1.50;color:{ink_lm};">{_esc(s2_sub)}</div>'
        f'</div>',
        f'<div style="position:absolute;left:844px;top:678px;width:444px;height:258px;'
        f'border-top:1px solid rgba(245,245,247,0.22);padding-top:26px;box-sizing:border-box;">'
        f'<div style="font-family:{FONT_NUM};font-size:48px;line-height:1.08;font-weight:700;color:{acc_d};">{_esc(s2_m1["value"])}</div>'
        f'<div style="font-family:{FONT_SERIF};font-size:30px;font-weight:700;margin-top:16px;color:{ink_l};">{_esc(s2_m1["label"])}</div>'
        f'<div style="font-family:{FONT_SANS};font-size:28px;line-height:1.48;margin-top:10px;color:{ink_ls};">{_esc(s2_m1["desc"])}</div>'
        f'</div>',
        f'<div style="position:absolute;left:1352px;top:678px;width:456px;height:258px;'
        f'border-top:1px solid rgba(245,245,247,0.22);padding-top:26px;box-sizing:border-box;">'
        f'<div style="font-family:{FONT_NUM};font-size:48px;line-height:1.08;font-weight:700;color:{ink_l};">{_esc(s2_m2["value"])}</div>'
        f'<div style="font-family:{FONT_SERIF};font-size:30px;font-weight:700;margin-top:16px;color:{ink_l};">{_esc(s2_m2["label"])}</div>'
        f'<div style="font-family:{FONT_SANS};font-size:28px;line-height:1.48;margin-top:10px;color:{ink_ls};">{_esc(s2_m2["desc"])}</div>'
        f'</div>',
        _footer(str(s2_cfg.get("footer") or f"{org} · 全景结构剖析"), 2, total, st, dark=True),
    ]
    slides_html.append(_wrap_slide(2, bg_d, ink_l, "\n  ".join(s2_parts), dark=True, transition="morph"))
    slides_meta.append({
        "slide_number": 2,
        "id": "dir-s02",
        "file": "web/slides/s02.html",
        "role": "cinematic_lens",
        "palette": st["dark_palette"],
        "bg": bg_d,
        "transition": "morph",
        "morph_anchors": ["lens-hero", "accent-rule"],
        "title": s2_title,
        "notes": "手法1（宽银幕全景展开）：金色锚线丝滑入位，上方 2.39:1 全景宽银幕与下方三区严格基线对齐。",
    })

    # ------------------------------------------------------------------
    # S3: [手法 2：原生 2K <a:srcRect> 镜窗推拉变焦（同一 2K 原图无缝推进至核心微距特写！）]
    # ------------------------------------------------------------------
    s3_title = str(s3_cfg.get("title") or "深入蓝宝石核心光路")
    s3_eyebrow = str(s3_cfg.get("eyebrow") or "MACRO LENS ZOOM · 2K 原生镜窗推近")
    s3_lens = str(s3_cfg.get("lens") or "30,18,44,62")
    s3_metric = str(s3_cfg.get("metric") or "f / 1.4")
    s3_mlbl = str(s3_cfg.get("metric_label") or "全开光圈零色散蓝宝石主镜组")
    s3_items = s3_cfg.get("items") if isinstance(s3_cfg.get("items"), list) and len(s3_cfg.get("items")) >= 2 else [
        {"title": "14 层纳米低反镀膜", "body": "逆光耀斑反射率压低至 0.15%，暗夜高光层次分毫毕现"},
        {"title": "2.4 微米级装配公差", "body": "激光干涉仪逐片校准，确保中心与边角同等锐利"},
    ]
    s3_parts = [
        # 与 S2 严格同图同锚点，仅 data-yf-lens 由全景推近至中心 44%×62% 细节，触发 PowerPoint 原生 60fps 镜头变焦！
        f'<img data-morph-id="lens-hero" data-yf-lens="{_esc_attr(s3_lens)}" src="{_esc_attr(asset_map["wide_2k"])}" alt="2K 原生微距镜窗特写" '
        f'style="position:absolute;left:108px;top:156px;width:960px;height:760px;object-fit:cover;"/>',
        f'<div style="position:absolute;left:1144px;top:156px;width:668px;font-family:{FONT_SANS};'
        f'font-size:28px;font-weight:700;letter-spacing:0.16em;color:{acc_d};white-space:nowrap;">{_esc(s3_eyebrow)}</div>',
        f'<h1 class="slide-title" style="position:absolute;left:1144px;top:214px;width:668px;margin:0;'
        f'font-family:{FONT_SERIF};font-size:54px;line-height:1.22;font-weight:700;color:{ink_l};">{_esc(s3_title)}</h1>',
        f'<div data-morph-id="accent-rule" style="position:absolute;left:1144px;top:358px;width:120px;height:3px;background:{acc_d};"></div>',
        f'<div style="position:absolute;left:1144px;top:394px;width:668px;font-family:{FONT_NUM};'
        f'font-size:94px;line-height:1.0;font-weight:700;letter-spacing:-0.02em;color:{acc_d};">{_esc(s3_metric)}</div>',
        f'<div style="position:absolute;left:1144px;top:502px;width:668px;font-family:{FONT_SANS};'
        f'font-size:28px;color:{ink_lm};">{_esc(s3_mlbl)}</div>',
    ]
    for idx, it in enumerate(s3_items[:2]):
        sy = 576 + idx * 172
        s3_parts.append(
            f'<div style="position:absolute;left:1144px;top:{sy}px;width:668px;height:152px;'
            f'border-top:1px solid rgba(245,245,247,0.18);padding-top:20px;box-sizing:border-box;">'
            f'<div style="font-family:{FONT_SERIF};font-size:32px;font-weight:700;color:{ink_l};">{_esc(it.get("title", ""))}</div>'
            f'<p style="font-family:{FONT_SANS};font-size:28px;line-height:1.48;margin:10px 0 0 0;color:{ink_ls};">{_esc(it.get("body", ""))}</p>'
            f'</div>'
        )
    s3_parts.append(_footer(str(s3_cfg.get("footer") or f"{org} · 光学微距解析"), 3, total, st, dark=True))
    slides_html.append(_wrap_slide(3, bg_d, ink_l, "\n  ".join(s3_parts), dark=True, transition="morph"))
    slides_meta.append({
        "slide_number": 3,
        "id": "dir-s03",
        "file": "web/slides/s03.html",
        "role": "macro_zoom",
        "palette": st["dark_palette"],
        "bg": bg_d,
        "transition": "morph",
        "morph_anchors": ["lens-hero", "accent-rule"],
        "title": s3_title,
        "notes": "手法2（原生 2K <a:srcRect> 镜窗推近）：共享同一张 2K 原图 Blob，镜头从全景丝滑推近至核心镜组细节。",
    })

    # ------------------------------------------------------------------
    # S4: [手法 3：0 黑闪纯光学淡入淡出 fade 680ms · 破暗入明三联展厅]
    # ------------------------------------------------------------------
    s4_title = str(s4_cfg.get("title") or "三境工艺协同，定义旗舰工业质感")
    s4_eyebrow = str(s4_cfg.get("eyebrow") or "CHAPTER 02 · 极简三联展厅")
    raw_panels = s4_cfg.get("panels") if isinstance(s4_cfg.get("panels"), list) and len(s4_cfg.get("panels")) >= 3 else [
        {"tag": "艺一 · 镜组", "value": "11 片", "title": "非球面蓝宝石", "body": "高折射率光学镜片，全开即现微米解析"},
        {"tag": "艺二 · 机身", "value": "Ti-6Al", "title": "阳极银钛整雕", "body": "温润哑光微喷砂，机身零外露结构螺钉"},
        {"tag": "艺三 · 暗夜", "value": "ISO 128K", "title": "纯净低噪暗场", "body": "双原生增益感光，暗夜高光顺滑无断层"},
    ]
    sq_keys = ("sq_1", "sq_2", "sq_3")
    xs = (108, 720, 1332)
    s4_parts = [
        f'<div style="position:absolute;left:108px;top:66px;width:960px;font-family:{FONT_SANS};'
        f'font-size:28px;font-weight:700;letter-spacing:0.16em;color:{acc_l};white-space:nowrap;">{_esc(s4_eyebrow)}</div>',
        f'<h1 class="slide-title" style="position:absolute;left:108px;top:124px;width:1520px;margin:0;'
        f'font-family:{FONT_SERIF};font-size:56px;line-height:1.18;font-weight:700;color:{ink_d};">{_esc(s4_title)}</h1>',
    ]
    for idx in range(3):
        px0 = xs[idx]
        p = raw_panels[idx]
        s4_parts.append(
            f'<div style="position:absolute;left:{px0}px;top:226px;width:480px;height:734px;'
            f'border-top:2px solid rgba(22,25,31,0.34);border-bottom:1px solid rgba(22,25,31,0.16);">'
            f'<div style="position:absolute;left:0px;top:514px;width:230px;font-family:{FONT_SERIF};'
            f'font-size:28px;font-weight:700;color:{acc_l};">{_esc(p.get("tag", ""))}</div>'
            f'<div style="position:absolute;right:0px;top:504px;width:230px;text-align:right;'
            f'font-family:{FONT_NUM};font-size:44px;font-weight:700;line-height:1.05;color:{ink_d};">{_esc(p.get("value", ""))}</div>'
            f'<div style="position:absolute;left:0px;top:568px;width:480px;height:1px;background:rgba(22,25,31,0.14);"></div>'
            f'<div style="position:absolute;left:0px;top:586px;width:480px;font-family:{FONT_SERIF};'
            f'font-size:30px;font-weight:700;color:{ink_d};">{_esc(p.get("title", ""))}</div>'
            f'<p style="position:absolute;left:0px;top:636px;width:480px;margin:0;font-family:{FONT_SANS};'
            f'font-size:28px;line-height:1.45;color:{ink_ds};">{_esc(p.get("body", ""))}</p>'
            f'</div>'
        )
        s4_parts.append(
            f'<img data-morph-id="gal-{idx + 1}" src="{_esc_attr(asset_map[sq_keys[idx]])}" alt="{_esc_attr(p.get("tag", ""))}" '
            f'style="position:absolute;left:{px0}px;top:244px;width:480px;height:480px;object-fit:cover;"/>'
        )
    s4_parts.append(_footer(str(s4_cfg.get("footer") or f"{org} · 工业工艺三联展厅"), 4, total, st, dark=False))
    slides_html.append(_wrap_slide(4, bg_l, ink_d, "\n  ".join(s4_parts), dark=False, transition="fade", transition_dur=680))
    slides_meta.append({
        "slide_number": 4,
        "id": "dir-s04",
        "file": "web/slides/s04.html",
        "role": "gallery",
        "palette": st["light_palette"],
        "bg": bg_l,
        "transition": "fade",
        "transition_dur": 680,
        "morph_anchors": ["gal-1", "gal-2", "gal-3"],
        "title": s4_title,
        "notes": "手法3（0黑闪纯光学淡入淡出）：破暗入明呼吸停顿，三联工艺展屏静谧展开。",
    })

    # ------------------------------------------------------------------
    # S5: [手法 4：画廊三选一聚焦 —— 中屏放大右侧 680px，余屏缩圆归位左下双徽章 (morph)]
    # ------------------------------------------------------------------
    s5_short = str(s5_cfg.get("short_title") or "银钛极境")[:4]
    s5_sub = str(s5_cfg.get("subtitle_inline") or "· 一体切削极简机身")
    s5_kpi = str(s5_cfg.get("metric") or "3.2×")
    s5_kpi_h = str(s5_cfg.get("metric_headline") or "机身抗扭刚度提升至传统镁合金三倍")
    s5_kpi_s = str(s5_cfg.get("metric_sub") or "无接缝一体腔体在零下 30°C 仍保持零偏移光轴")
    s5_laws = s5_cfg.get("items") if isinstance(s5_cfg.get("items"), list) and len(s5_cfg.get("items")) >= 2 else [
        {"title": "01 · 整块五轴数控铣削", "body": "单块航空钛胚历经 42 道精加工，公差严控在 ±0.01mm"},
        {"title": "02 · 极简隐藏式散热风道", "body": "高码率 8K 连续录制 90 分钟机身温升低于 6.5°C"},
    ]
    s5_parts = [
        f'<div style="position:absolute;left:108px;top:68px;width:960px;font-family:{FONT_SANS};'
        f'font-size:28px;font-weight:700;letter-spacing:0.16em;color:{acc_l};white-space:nowrap;">FOCUS · 核心工艺深度拆解</div>',
        f'<h1 class="slide-title" data-morph-id="short-head" '
        f'style="position:absolute;left:108px;top:126px;width:320px;margin:0;'
        f'font-family:{FONT_SERIF};font-size:64px;line-height:1.2;font-weight:700;color:{ink_d};">{_esc(s5_short)}</h1>',
        f'<div style="position:absolute;left:392px;top:148px;width:680px;font-family:{FONT_SANS};'
        f'font-size:32px;font-weight:500;color:{ink_ds};">{_esc(s5_sub)}</div>',
        f'<div data-morph-id="accent-rule-l" style="position:absolute;left:108px;top:218px;width:128px;height:3px;background:{acc_l};"></div>',
        f'<div style="position:absolute;left:108px;top:270px;width:300px;font-family:{FONT_NUM};'
        f'font-size:108px;line-height:1.0;font-weight:700;letter-spacing:-0.03em;color:{acc_l};white-space:nowrap;">{_esc(s5_kpi)}</div>',
        f'<div style="position:absolute;left:420px;top:284px;width:620px;font-family:{FONT_SERIF};'
        f'font-size:34px;line-height:1.38;font-weight:700;color:{ink_d};">{_esc(s5_kpi_h)}</div>',
        f'<div style="position:absolute;left:420px;top:340px;width:620px;font-family:{FONT_SANS};'
        f'font-size:28px;line-height:1.45;color:{ink_ds};">{_esc(s5_kpi_s)}</div>',
    ]
    for idx, lw in enumerate(s5_laws[:2]):
        ly = 454 + idx * 150
        s5_parts.append(
            f'<div style="position:absolute;left:108px;top:{ly}px;width:920px;border-top:1px solid rgba(22,25,31,0.16);padding-top:26px;">'
            f'<div style="font-family:{FONT_SERIF};font-size:32px;font-weight:700;color:{ink_d};">{_esc(lw.get("title", ""))}</div>'
            f'<div style="font-family:{FONT_SANS};font-size:28px;margin-top:8px;color:{ink_ds};">{_esc(lw.get("body", ""))}</div>'
            f'</div>'
        )
    s5_parts.extend([
        f'<div style="position:absolute;left:108px;top:762px;width:520px;font-family:{FONT_SANS};font-size:28px;color:{ink_dm};">关联工艺 · 镜组 / 暗夜</div>',
        '<div style="position:absolute;left:108px;top:812px;width:136px;height:136px;border-radius:50%;border:1px solid rgba(22,25,31,0.22);box-sizing:border-box;pointer-events:none;"></div>',
        f'<img data-morph-id="gal-1" data-yf-crop="circle" src="{_esc_attr(asset_map["sq_1"])}" alt="关联工艺一" '
        f'style="position:absolute;left:116px;top:820px;width:120px;height:120px;object-fit:cover;"/>',
        '<div style="position:absolute;left:272px;top:812px;width:136px;height:136px;border-radius:50%;border:1px solid rgba(22,25,31,0.22);box-sizing:border-box;pointer-events:none;"></div>',
        f'<img data-morph-id="gal-3" data-yf-crop="circle" src="{_esc_attr(asset_map["sq_3"])}" alt="关联工艺三" '
        f'style="position:absolute;left:280px;top:820px;width:120px;height:120px;object-fit:cover;"/>',
        f'<img data-morph-id="gal-2" src="{_esc_attr(asset_map["sq_2"])}" alt="聚焦主工艺实景" '
        f'style="position:absolute;left:1132px;top:210px;width:680px;height:680px;object-fit:cover;"/>',
        f'<div style="position:absolute;left:1132px;top:912px;width:680px;text-align:right;font-family:{FONT_SANS};font-size:28px;color:{ink_dm};">'
        f'{_esc(str(s5_cfg.get("caption") or "银钛一体实拍 · 漫反射天然石台"))}</div>',
        _footer(str(s5_cfg.get("footer") or f"{org} · 机身结构实测"), 5, total, st, dark=False),
    ])
    slides_html.append(_wrap_slide(5, bg_l, ink_d, "\n  ".join(s5_parts), dark=False, transition="morph"))
    slides_meta.append({
        "slide_number": 5,
        "id": "dir-s05",
        "file": "web/slides/s05.html",
        "role": "detail",
        "palette": st["light_palette"],
        "bg": bg_l,
        "transition": "morph",
        "morph_anchors": ["gal-1", "gal-2", "gal-3", "short-head", "accent-rule-l"],
        "title": f"{s5_short} {s5_sub}",
        "notes": "手法4（画廊三选一聚焦）：中屏放大至右侧 680px 主位，左右双屏缩圆收纳为左下双徽章。",
    })

    # ------------------------------------------------------------------
    # S6: [手法 5：全稿唯一 1 次极克制 4 字短词平滑 (morph-char) + 原生高阶哑铃图 + 旋环起点]
    # ------------------------------------------------------------------
    s6_short = str(s6_cfg.get("short_title") or "极境实测")[:4]
    s6_sub = str(s6_cfg.get("subtitle_inline") or "· 实验室量化光学对标")
    chart_spec = s6_cfg.get("chart") if isinstance(s6_cfg.get("chart"), dict) else {
        "id": "dir-dumbbell",
        "type": "dumbbell",
        "title": "上代旗舰 vs 2026 极境光学 · 四大核心指标实测（满分 100）",
        "start_label": "上代旗舰",
        "end_label": "2026 极境",
        "unit": " 分",
        "items": [
            {"label": "边缘锐度解析", "start": 68, "end": 97, "highlight": True},
            {"label": "逆光抗眩表现", "start": 61, "end": 95},
            {"label": "暗场动态范围", "start": 72, "end": 98, "highlight": True},
            {"label": "连续录制温控", "start": 64, "end": 93},
        ],
    }
    chart_id = str(chart_spec.get("id") or "dir-dumbbell")
    chart_spec = dict(chart_spec, id=chart_id)
    s6_parts = [
        f'<div style="position:absolute;left:108px;top:68px;width:960px;font-family:{FONT_SANS};'
        f'font-size:28px;font-weight:700;letter-spacing:0.16em;color:{acc_l};white-space:nowrap;">CHAPTER 03 · 实验室量化验证</div>',
        f'<h1 class="slide-title" data-morph-id="short-head" '
        f'style="position:absolute;left:108px;top:126px;width:300px;margin:0;'
        f'font-family:{FONT_SERIF};font-size:64px;line-height:1.2;font-weight:700;color:{ink_d};">{_esc(s6_short)}</h1>',
        f'<div style="position:absolute;left:382px;top:148px;width:960px;font-family:{FONT_SANS};'
        f'font-size:32px;font-weight:500;color:{ink_ds};">{_esc(s6_sub)}</div>',
        f'<div data-morph-id="accent-rule-l" style="position:absolute;left:108px;top:218px;width:160px;height:3px;background:{acc_l};"></div>',
        f'<div data-yf-advanced-chart="{_esc_attr(chart_id)}" '
        f'style="position:absolute;left:104px;top:256px;width:1080px;height:684px;"></div>',
    ]
    if asset_map.get("orbit_ring"):
        s6_parts.append(
            f'<img data-morph-id="orbit-ring" data-pptx-rot="75" src="{_esc_attr(asset_map["orbit_ring"])}" alt="天仪金环" '
            f'style="position:absolute;left:1234px;top:226px;width:572px;height:572px;pointer-events:none;"/>'
        )
    s6_parts.extend([
        f'<img data-yf-crop="circle" src="{_esc_attr(asset_map["sq_1"])}" alt="光学核心圆窗" '
        f'style="position:absolute;left:1296px;top:288px;width:448px;height:448px;object-fit:cover;"/>',
        f'<div style="position:absolute;left:1234px;top:824px;width:572px;text-align:center;'
        f'font-family:{FONT_SERIF};font-size:30px;font-weight:700;color:{acc_l};">'
        f'{_esc(str(s6_cfg.get("badge_title") or "DxO 光学实测 97 分"))}</div>',
        f'<div style="position:absolute;left:1234px;top:870px;width:572px;text-align:center;'
        f'font-family:{FONT_SANS};font-size:28px;color:{ink_dm};">'
        f'{_esc(str(s6_cfg.get("badge_sub") or "全画幅定焦历史最高解析纪录"))}</div>',
        _footer(str(s6_cfg.get("footer") or f"{org} · 光学实验室量化基准"), 6, total, st, dark=False),
    ])
    slides_html.append(_wrap_slide(6, bg_l, ink_d, "\n  ".join(s6_parts), dark=False, transition="morph-char", transition_dur=980))
    slides_meta.append({
        "slide_number": 6,
        "id": "dir-s06",
        "file": "web/slides/s06.html",
        "role": "data",
        "palette": st["light_palette"],
        "bg": bg_l,
        "transition": "morph-char",
        "transition_dur": 980,
        "morph_anchors": ["short-head", "accent-rule-l"] + (["orbit-ring"] if asset_map.get("orbit_ring") else []),
        "title": f"{s6_short} {s6_sub}",
        "advanced_charts": [chart_spec],
        "notes": "手法5（全稿唯一1次极克制4字短题平滑）：仅共享2字顺向平移，杜绝满屏乱飞；左侧展开原生高阶图。",
    })

    # ------------------------------------------------------------------
    # S7: [手法 6：天仪环顺旋收束右上 + 三栏无框旗舰对比 (morph+rotate)]
    # ------------------------------------------------------------------
    s7_title = str(s7_cfg.get("title") or "超越传统堆料，性能与便携双领跑")
    raw_cols = s7_cfg.get("columns") if isinstance(s7_cfg.get("columns"), list) and len(s7_cfg.get("columns")) >= 3 else [
        {"title": "传统重型单反镜头", "sub": "体积庞大 · 沉重难携", "metric": "78 分", "m2": "重量：940 g", "m3": "镀膜：普通多层", "desc": "光学素质尚可但体量笨重，<br/>外拍极易疲劳且难以随身携带。", "highlight": False},
        {"title": "消费级塑料变焦", "sub": "轻便廉价 · 边角发虚", "metric": "62 分", "m2": "重量：320 g", "m3": "镀膜：单层抗反", "desc": "大光圈紫边与逆光眩光明显，<br/>难以满足专业暗夜与大画幅输出。", "highlight": False},
        {"title": "2026 极境光学", "sub": "我方 · 银钛全非球面", "metric": "97 分", "m2": "重量：380 g", "m3": "镀膜：14 层纳米", "desc": "以 40% 体积跑出 97 分巅峰解析，<br/>兼顾大师级影调与全天候随行。", "highlight": True},
    ]
    s7_parts = [
        f'<div style="position:absolute;left:108px;top:68px;width:960px;font-family:{FONT_SANS};'
        f'font-size:28px;font-weight:700;letter-spacing:0.16em;color:{acc_l};white-space:nowrap;">BENCHMARK · 行业旗舰终评对照</div>',
        f'<h1 class="slide-title" style="position:absolute;left:108px;top:126px;width:1420px;margin:0;'
        f'font-family:{FONT_SERIF};font-size:56px;line-height:1.2;font-weight:700;color:{ink_d};">{_esc(s7_title)}</h1>',
        f'<div data-morph-id="accent-rule-l" style="position:absolute;left:108px;top:214px;width:200px;height:3px;background:{acc_l};"></div>',
    ]
    if asset_map.get("orbit_ring"):
        s7_parts.append(
            f'<img data-morph-id="orbit-ring" data-pptx-rot="195" src="{_esc_attr(asset_map["orbit_ring"])}" alt="旋落右上金环" '
            f'style="position:absolute;left:1654px;top:52px;width:148px;height:148px;pointer-events:none;"/>'
        )
    col_xs = (108, 696, 1284)
    for idx in range(3):
        c = raw_cols[idx]
        cx = col_xs[idx]
        is_hl = bool(c.get("highlight"))
        desc_safe = _esc(c.get("desc", "")).replace("&lt;br/&gt;", "<br/>").replace("&lt;br&gt;", "<br/>")
        if is_hl:
            s7_parts.append(
                f'<div style="position:absolute;left:{cx}px;top:276px;width:528px;height:626px;'
                f'background:{st["highlight_bg_light"]};border-top:4px solid {acc_l};padding:38px 36px;box-sizing:border-box;">'
                f'<div style="font-family:{FONT_SERIF};font-size:36px;font-weight:700;color:{acc_l};">{_esc(c.get("title", ""))}</div>'
                f'<div style="font-family:{FONT_SANS};font-size:28px;margin-top:10px;color:{ink_ds};">{_esc(c.get("sub", ""))}</div>'
                f'<div style="margin-top:42px;padding-top:26px;border-top:1px solid rgba(44,94,158,0.28);">'
                f'<div style="font-family:{FONT_NUM};font-size:78px;font-weight:700;line-height:1.05;color:{acc_l};">{_esc(c.get("metric", ""))}</div>'
                f'<div style="font-family:{FONT_SANS};font-size:28px;margin-top:16px;color:{ink_d};font-weight:700;">{_esc(c.get("m2", ""))}</div>'
                f'<div style="font-family:{FONT_SANS};font-size:28px;margin-top:8px;color:{ink_d};font-weight:700;">{_esc(c.get("m3", ""))}</div>'
                f'</div>'
                f'<p style="font-family:{FONT_SANS};font-size:28px;line-height:1.52;margin:30px 0 0 0;color:{ink_d};">{desc_safe}</p>'
                f'</div>'
            )
        else:
            bl = "border-left:1px solid rgba(22,25,31,0.16);" if idx > 0 else ""
            pad_l = 36 if idx > 0 else 0
            s7_parts.append(
                f'<div style="position:absolute;left:{cx}px;top:276px;width:540px;height:626px;{bl}'
                f'padding:38px 24px 38px {pad_l}px;box-sizing:border-box;">'
                f'<div style="font-family:{FONT_SERIF};font-size:36px;font-weight:700;color:{ink_d};">{_esc(c.get("title", ""))}</div>'
                f'<div style="font-family:{FONT_SANS};font-size:28px;margin-top:10px;color:{ink_dm};">{_esc(c.get("sub", ""))}</div>'
                f'<div style="margin-top:42px;padding-top:26px;border-top:1px solid rgba(22,25,31,0.14);">'
                f'<div style="font-family:{FONT_NUM};font-size:78px;font-weight:700;line-height:1.05;color:{ink_ds};">{_esc(c.get("metric", ""))}</div>'
                f'<div style="font-family:{FONT_SANS};font-size:28px;margin-top:16px;color:{ink_dm};">{_esc(c.get("m2", ""))}</div>'
                f'<div style="font-family:{FONT_SANS};font-size:28px;margin-top:8px;color:{ink_dm};">{_esc(c.get("m3", ""))}</div>'
                f'</div>'
                f'<p style="font-family:{FONT_SANS};font-size:28px;line-height:1.52;margin:30px 0 0 0;color:{ink_ds};">{desc_safe}</p>'
                f'</div>'
            )
    s7_parts.append(_footer(str(s7_cfg.get("footer") or f"{org} · 行业竞品基准对照"), 7, total, st, dark=False))
    slides_html.append(_wrap_slide(7, bg_l, ink_d, "\n  ".join(s7_parts), dark=False, transition="morph"))
    slides_meta.append({
        "slide_number": 7,
        "id": "dir-s07",
        "file": "web/slides/s07.html",
        "role": "comparison",
        "palette": st["light_palette"],
        "bg": bg_l,
        "transition": "morph",
        "morph_anchors": ["accent-rule-l"] + (["orbit-ring"] if asset_map.get("orbit_ring") else []),
        "title": s7_title,
        "notes": "手法6（天仪环顺旋 75°→195° 收束右上 + 三栏无框终评对照）。",
    })

    # ------------------------------------------------------------------
    # S8: [手法 7：0 黑闪纯光学淡入淡出 fade 760ms · 零接缝羽化静谧收官]
    # ------------------------------------------------------------------
    fin_dark = st["finale_mode"] != "paper-strip"
    fin_bg = bg_d if fin_dark else bg_l
    fin_ink = ink_l if fin_dark else ink_d
    fin_sec = ink_ls if fin_dark else ink_ds
    fin_acc = acc_d if fin_dark else acc_l
    fin_line = "rgba(245,245,247,0.16)" if fin_dark else "rgba(22,25,31,0.16)"
    s8_title = str(s8_cfg.get("title") or "见所未见，敬呈 2026")
    s8_sub = str(s8_cfg.get("subtitle") or "请评审委员会核准量产与全球首展节点，下周一正式锁模投产。")
    raw_ms = s8_cfg.get("milestones") if isinstance(s8_cfg.get("milestones"), list) and len(s8_cfg.get("milestones")) >= 3 else [
        {"title": "Q1 · 光学模组锁模", "body": "光学制造部｜2027-03-15 完成首批 5,000 套蓝宝石镜片全检"},
        {"title": "Q2 · 全球媒体品鉴", "body": "品牌策展部｜2027-06-01 同步开启东京、慕尼黑与上海首展"},
        {"title": "Q3 · 旗舰正式交付", "body": "供应链中心｜2027-09-15 启动全球首批编号典藏版交付"},
    ]
    s8_parts = [
        f'<img src="{_esc_attr(asset_map["finale_img"])}" alt="收官零接缝羽化主图" '
        f'style="position:absolute;left:880px;top:452px;width:1040px;height:628px;object-fit:cover;pointer-events:none;"/>',
        f'<div style="position:absolute;left:120px;top:116px;width:820px;font-family:{FONT_SANS};'
        f'font-size:28px;font-weight:700;letter-spacing:0.20em;color:{fin_acc};">CLOSING · LAUNCH MILESTONES</div>',
        f'<h1 class="slide-title" style="position:absolute;left:120px;top:188px;width:1160px;margin:0;'
        f'font-family:{FONT_SERIF};font-size:78px;line-height:1.18;font-weight:700;color:{fin_ink};">{_esc(s8_title)}</h1>',
        f'<p style="position:absolute;left:120px;top:308px;width:840px;margin:0;font-family:{FONT_SANS};'
        f'font-size:28px;line-height:1.50;color:{fin_sec};">{_esc(s8_sub)}</p>',
        f'<div style="position:absolute;left:120px;top:392px;width:820px;height:2px;background:{fin_acc};"></div>',
    ]
    for idx, ms in enumerate(raw_ms[:3]):
        my = 436 + idx * 144
        bt = f"border-top:1px solid {fin_line};" if idx > 0 else ""
        s8_parts.append(
            f'<div style="position:absolute;left:120px;top:{my}px;width:820px;height:132px;{bt}padding-top:18px;box-sizing:border-box;">'
            f'<div style="font-family:{FONT_SERIF};font-size:32px;font-weight:700;color:{fin_ink};">{_esc(ms.get("title", ""))}</div>'
            f'<div style="font-family:{FONT_SANS};font-size:28px;margin-top:8px;color:{fin_sec};white-space:nowrap;">{_esc(ms.get("body", ""))}</div>'
            f'</div>'
        )
    s8_parts.append(_footer(str(s8_cfg.get("footer") or f"{org} · 终审定案版"), 8, total, st, dark=fin_dark))
    slides_html.append(_wrap_slide(8, fin_bg, fin_ink, "\n  ".join(s8_parts), dark=fin_dark, transition="fade", transition_dur=760))
    slides_meta.append({
        "slide_number": 8,
        "id": "dir-s08",
        "file": "web/slides/s08.html",
        "role": "finale",
        "palette": st["dark_palette"] if fin_dark else st["light_palette"],
        "bg": fin_bg,
        "transition": "fade",
        "transition_dur": 760,
        "morph_anchors": [],
        "title": s8_title,
        "notes": "手法7（0黑闪纯光学淡入淡出收官）：零接缝羽化视觉与三项落地节点静谧定格。",
    })

    for idx, content in enumerate(slides_html, start=1):
        (slides_dir / f"s{idx:02d}.html").write_text(content, encoding="utf-8", newline="\n")

    theme_payload = {
        "schema_version": "3.2.0",
        "palette": st["dark_palette"],
        "motion": "cinematic",
        "fonts": {"display": FONT_SERIF, "sans": FONT_SANS, "num": FONT_NUM},
        "tokens": {
            "name": st["dark_palette"],
            "is_dark": True,
            "bg": bg_d,
            "surface": st["highlight_bg_dark"],
            "surface_alt": "#222630",
            "text": ink_l,
            "text_secondary": ink_ls,
            "text_muted": ink_lm,
            "accent": acc_d,
            "accent_secondary": acc_l,
            "hairline": "rgba(245,245,247,0.16)",
        },
    }
    (out_dir / "web" / "theme.json").write_text(
        json.dumps(theme_payload, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
    )

    deck_manifest = {
        "schema_version": "3.2.0",
        "director_schema": SCHEMA_VERSION,
        "director_style": style_key,
        "title": title,
        "subtitle": subtitle,
        "eyebrow": eyebrow,
        "footer": org,
        "ratio": "16:9",
        "canvas": [1920, 1080],
        "palette": st["dark_palette"],
        "font_style": "editorial-serif",
        "motion": "cinematic",
        "theme": "web/theme.json",
        "slides": slides_meta,
    }
    manifest_path.write_text(json.dumps(deck_manifest, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")

    return {
        "ok": True,
        "schema": SCHEMA_VERSION,
        "deck": str(out_dir),
        "style": style_key,
        "slides": total,
        "transition_rhythm": [s["transition"] for s in slides_meta],
        "assets": asset_map,
    }


def _build_arg_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(prog="director_engine.py", description="yf-ppt v4.12.0 电影导演级一键全自动编舞引擎")
    p.add_argument("--list-styles", action="store_true", help="列出全部内置导演风格预设 JSON")
    p.add_argument("--brief", type=Path, help="输入极简大纲 brief.json 路径")
    p.add_argument("--out", type=Path, help="输出演示项目目录")
    p.add_argument("--media-dir", type=Path, default=None, help="可选：原始高清素材目录")
    p.add_argument("--style", default=None, choices=tuple(DIRECTOR_STYLES.keys()), help="覆盖导演风格预设")
    p.add_argument("--overwrite", action="store_true", help="允许覆盖已有目录的 yf-deck.json")
    return p


def main(argv: list[str] | None = None) -> int:
    parser = _build_arg_parser()
    args = parser.parse_args(argv)
    if args.list_styles:
        print(json.dumps(list_director_styles(), ensure_ascii=False, indent=2))
        return 0
    if args.brief is None or args.out is None:
        parser.print_help(sys.stderr)
        return 1
    if not args.brief.is_file():
        print(json.dumps({"ok": False, "error": f"大纲文件不存在: {args.brief}"}, ensure_ascii=False), file=sys.stderr)
        return 1
    brief_data = json.loads(args.brief.read_text(encoding="utf-8-sig"))
    res = direct_deck(args.out, brief_data, media_dir=args.media_dir, style=args.style, overwrite=args.overwrite)
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
