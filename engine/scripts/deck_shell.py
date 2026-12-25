#!/usr/bin/env python3
"""Deterministic Deck Shell Assembler for oil-slide (16:9, 3:4, 9:16, 1:1).

Strips 150+ lines of repetitive HTML/CSS/JS boilerplate (@font-face CJK weight
binding, seamless no-letterbox .deck-stage scaling, fitStage(),
?slide=1..N capture mode, keyboard/click navigation, subtle controls) into a
single reusable assembler so agents only emit compact per-slide fragments:
    { "slide_number": 1, "bg": "#F4EFE3", "css": "...", "html": "..." }

Supports both Python import (`assemble_deck_html`, `compose_deck_file`) and CLI:
    python3 scripts/deck_shell.py --input fragments.json --out web/index.html --json
    python3 scripts/deck_shell.py --slides-dir fragments/ --theme theme.json --out web/index.html --json
"""
from __future__ import annotations

import argparse
import html as html_lib
from html.parser import HTMLParser
import json
import re
import sys
from pathlib import Path
from typing import Any

if __package__:
    from ._runtime_utils import configure_utf8_stdio
else:
    from _runtime_utils import configure_utf8_stdio

CANVAS_PRESETS: dict[str, tuple[int, int, str]] = {
    "16:9": (1920, 1080, "16:9"),
    "3:4": (1080, 1440, "3:4"),
    "9:16": (1080, 1920, "9:16"),
    "1:1": (1440, 1440, "1:1"),
    "1920x1080": (1920, 1080, "16:9"),
    "1080x1440": (1080, 1440, "3:4"),
    "1080x1920": (1080, 1920, "9:16"),
    "1440x1440": (1440, 1440, "1:1"),
}


def resolve_canvas_dimensions(
    ratio: str | None = None,
    width: int | None = None,
    height: int | None = None,
    theme: dict[str, Any] | None = None,
) -> tuple[int, int, str]:
    """Resolve (canvas_w, canvas_h, ratio_str) from explicit args or theme config (default 16:9 -> 1920x1080)."""
    theme_cfg = theme if isinstance(theme, dict) else {}
    w = width if width is not None else theme_cfg.get("width")
    h = height if height is not None else theme_cfg.get("height")
    canvas_obj = theme_cfg.get("canvas")
    if isinstance(canvas_obj, dict):
        w = w if w is not None else canvas_obj.get("width")
        h = h if h is not None else canvas_obj.get("height")
        if ratio is None and canvas_obj.get("ratio"):
            ratio = str(canvas_obj["ratio"])
    if w is not None and h is not None:
        cw, ch = int(w), int(h)
        if cw > 0 and ch > 0:
            preset = CANVAS_PRESETS.get(f"{cw}x{ch}")
            return (cw, ch, preset[2] if preset else f"{cw}:{ch}")

    raw_ratio = (
        ratio
        or theme_cfg.get("ratio")
        or theme_cfg.get("aspect_ratio")
        or (canvas_obj if isinstance(canvas_obj, str) else None)
        or theme_cfg.get("size")
    )
    if raw_ratio:
        token = str(raw_ratio).strip().lower().replace("×", "x").replace("/", ":")
        if token in CANVAS_PRESETS:
            return CANVAS_PRESETS[token]
        m = re.fullmatch(r"(\d+)\s*x\s*(\d+)", token)
        if m:
            cw, ch = int(m.group(1)), int(m.group(2))
            if cw > 0 and ch > 0:
                preset = CANVAS_PRESETS.get(f"{cw}x{ch}")
                return (cw, ch, preset[2] if preset else f"{cw}:{ch}")
        raise ValueError(
            f"Unsupported canvas ratio/size: {raw_ratio!r} (expected '16:9', '3:4', '9:16', '1:1', or 'WxH')"
        )

    return (1920, 1080, "16:9")


HEX_RE = re.compile(r"#([0-9a-fA-F]{6}|[0-9a-fA-F]{3})\b")
RGB_RE = re.compile(r"rgba?\(\s*(\d{1,3})\s*[,\s]\s*(\d{1,3})\s*[,\s]\s*(\d{1,3})", re.IGNORECASE)


def _extract_solid_hex(bg: str | None, fallback: str = "#FFFFFF") -> str:
    """Extract a clean 6-digit solid fallback hex color from any CSS background string."""
    for candidate in (bg, fallback):
        if not candidate:
            continue
        m = HEX_RE.search(candidate)
        if m:
            h = m.group(1)
            if len(h) == 3:
                h = "".join(c * 2 for c in h)
            return f"#{h.upper()}"
        mr = RGB_RE.search(candidate)
        if mr:
            r = max(0, min(255, int(mr.group(1))))
            g = max(0, min(255, int(mr.group(2))))
            b = max(0, min(255, int(mr.group(3))))
            return f"#{r:02X}{g:02X}{b:02X}"
    return "#FFFFFF"


def _escape_double_quoted_attr(val: str) -> str:
    return (
        val.replace("&", "&amp;")
        .replace('"', "&quot;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
    )


def _escape_css_url(url: str) -> str:
    return url.strip().replace("\\", "\\\\").replace("'", "%27").replace('"', "%22")


def _infer_polarity(bg: str | None, fallback: str = "light") -> str:
    """Infer 'light' or 'dark' polarity from the first hex color in a CSS background."""
    if not bg:
        return fallback
    m = HEX_RE.search(bg)
    if not m:
        return fallback
    h = m.group(1)
    if len(h) == 3:
        h = "".join(c * 2 for c in h)
    r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
    lum = (0.2126 * r + 0.7152 * g + 0.0722 * b) / 255.0
    return "light" if lum >= 0.5 else "dark"


def _build_font_faces(font_style: str) -> tuple[str, str, str, str, str]:
    """Emit full 400–900 @font-face rules using curated free-commercial CJK + Latin fonts.

    Supported `font_style` presets:
      - 'sans'      : MiSans / Alibaba PuHuiTi 3.0 (400–900) + Plus Jakarta Sans + JetBrains Mono
      - 'tech'          : Noto Sans SC / MiSans + Bahnschrift / Space Grotesk + JetBrains Mono
      - 'editorial-tech': Noto Serif SC + Georgia display paired with Noto Sans SC body & Bahnschrift tabular nums
      - 'serif'         : Source Han Serif CN / Noto Serif SC (400–900) + Fraunces + IBM Plex Mono
      - 'editorial' : Zhuque Fangsong + Instrument Serif + IBM Plex Mono
      - 'poster'    : Alimama ShuHeiTi + MiSans / Alibaba PuHuiTi 3.0 + Syne / Space Grotesk
      - 'kinetic'   : Smiley Sans (得意黑, OFL) + Space Grotesk + MiSans
      - 'wenkai'    : LXGW WenKai (霞鹜文楷, OFL) + Plus Jakarta Sans + IBM Plex Mono

    CRITICAL: In macOS fallback chains, local('HiraginoSansGB-W6') MUST precede
    local('PingFangSC-Semibold') so hosts without custom fonts still render heavy strokes.
    """
    style = (font_style or "sans").strip().lower()

    # Core commercial-free CJK @font-face ladders (400..900 real weights, zero-network local first, macOS/Windows/Linux fallback)
    heavy_cjk_800 = (
        "local('AlibabaPuHuiTi_3_95_ExtraBold'), local('Alibaba PuHuiTi 3.0 95 ExtraBold'), "
        "local('AlibabaPuHuiTi_3_105_Heavy'), local('Alibaba PuHuiTi 3.0 105 Heavy'), "
        "local('AlibabaPuHuiTi_3_115_Black'), local('Alibaba PuHuiTi 3.0 115 Black'), "
        "local('AlimamaShuHeiTi'), local('Alimama ShuHeiTi Bold'), "
        "local('Source Han Sans SC Heavy'), local('SourceHanSansSC-Heavy'), local('Source Han Sans CN Heavy'), "
        "local('Noto Sans CJK SC Black'), local('NotoSansCJKsc-Black'), "
        "local('Lantinghei SC Heavy'), local('FZLanTingHeiS-H-GB'), "
        "local('AlibabaPuHuiTi_3_85_Bold'), local('Alibaba PuHuiTi 3.0 85 Bold'), "
        "local('HiraginoSansGB-W6'), local('PingFangSC-Semibold'), "
        "local('Noto Sans CJK SC Bold'), local('NotoSansCJKsc-Bold'), local('Microsoft YaHei Bold')"
    )
    heavy_cjk_900 = (
        "local('AlibabaPuHuiTi_3_115_Black'), local('Alibaba PuHuiTi 3.0 115 Black'), "
        "local('AlibabaPuHuiTi_3_105_Heavy'), local('Alibaba PuHuiTi 3.0 105 Heavy'), "
        "local('AlimamaShuHeiTi'), local('Alimama ShuHeiTi Bold'), "
        "local('Source Han Sans SC Heavy'), local('SourceHanSansSC-Heavy'), local('Source Han Sans CN Heavy'), "
        "local('Noto Sans CJK SC Black'), local('NotoSansCJKsc-Black'), "
        "local('Lantinghei SC Heavy'), local('FZLanTingHeiS-H-GB'), "
        "local('AlibabaPuHuiTi_3_95_ExtraBold'), local('Alibaba PuHuiTi 3.0 95 ExtraBold'), "
        "local('AlibabaPuHuiTi_3_85_Bold'), local('Alibaba PuHuiTi 3.0 85 Bold'), "
        "local('HiraginoSansGB-W6'), local('PingFangSC-Semibold'), "
        "local('Noto Sans CJK SC Bold'), local('NotoSansCJKsc-Bold'), local('Microsoft YaHei Bold')"
    )
    bold_cjk_700 = (
        "local('AlibabaPuHuiTi_3_85_Bold'), local('Alibaba PuHuiTi 3.0 85 Bold'), "
        "local('Source Han Sans SC Bold'), local('SourceHanSansSC-Bold'), "
        "local('Noto Sans CJK SC Bold'), local('NotoSansCJKsc-Bold'), "
        "local('HiraginoSansGB-W6'), local('PingFangSC-Semibold'), local('Microsoft YaHei Bold')"
    )
    shared_faces = f"""    /* Alibaba PuHuiTi 3.0 — full 400..900 weight ladder (Free Commercial) */
    @font-face {{
      font-family: 'AlibabaPuHuiTi3';
      src: local('AlibabaPuHuiTi_3_55_Regular'), local('Alibaba PuHuiTi 3.0 55 Regular'), local('PingFangSC-Regular'), local('HiraginoSansGB-W3'), local('Noto Sans CJK SC'), local('NotoSansCJKsc-Regular'), local('Source Han Sans SC'), local('Microsoft YaHei'), local('WenQuanYi Micro Hei');
      font-weight: 400;
      font-style: normal;
    }}
    @font-face {{
      font-family: 'AlibabaPuHuiTi3';
      src: local('AlibabaPuHuiTi_3_65_Medium'), local('Alibaba PuHuiTi 3.0 65 Medium'), local('PingFangSC-Medium'), local('HiraginoSansGB-W3'), local('Noto Sans CJK SC Medium'), local('NotoSansCJKsc-Medium'), local('Source Han Sans SC Medium'), local('Microsoft YaHei');
      font-weight: 500;
      font-style: normal;
    }}
    @font-face {{
      font-family: 'AlibabaPuHuiTi3';
      src: local('AlibabaPuHuiTi_3_75_SemiBold'), local('Alibaba PuHuiTi 3.0 75 SemiBold'), local('HiraginoSansGB-W6'), local('PingFangSC-Semibold'), local('Noto Sans CJK SC Bold'), local('NotoSansCJKsc-Bold'), local('Source Han Sans SC Bold'), local('Microsoft YaHei Bold');
      font-weight: 600;
      font-style: normal;
    }}
    @font-face {{
      font-family: 'AlibabaPuHuiTi3';
      src: {bold_cjk_700};
      font-weight: 700;
      font-style: normal;
    }}
    @font-face {{
      font-family: 'AlibabaPuHuiTi3';
      src: {heavy_cjk_800};
      font-weight: 800;
      font-style: normal;
    }}
    @font-face {{
      font-family: 'AlibabaPuHuiTi3';
      src: {heavy_cjk_900};
      font-weight: 900;
      font-style: normal;
    }}

    /* Alimama ShuHeiTi — heavy poster display sans (Free Commercial) */
    @font-face {{
      font-family: 'AlimamaShuHei';
      src: local('AlimamaShuHeiTi'), local('Alimama ShuHeiTi Bold'), local('AlibabaPuHuiTi_3_115_Black'), local('Alibaba PuHuiTi 3.0 115 Black'), local('AlibabaPuHuiTi_3_105_Heavy'), local('Alibaba PuHuiTi 3.0 105 Heavy'), local('Source Han Sans SC Heavy'), local('SourceHanSansSC-Heavy'), local('Source Han Sans CN Heavy'), local('Noto Sans CJK SC Black'), local('NotoSansCJKsc-Black'), local('Lantinghei SC Heavy'), local('FZLanTingHeiS-H-GB'), local('AlibabaPuHuiTi_3_95_ExtraBold'), local('Alibaba PuHuiTi 3.0 95 ExtraBold'), local('AlibabaPuHuiTi_3_85_Bold'), local('Alibaba PuHuiTi 3.0 85 Bold'), local('HiraginoSansGB-W6'), local('PingFangSC-Semibold'), local('Microsoft YaHei Bold');
      font-weight: 600 900;
      font-style: normal;
    }}

    /* Smiley Sans (得意黑) — narrow kinetic oblique display (OFL 1.1) */
    @font-face {{
      font-family: 'SmileySans';
      src: local('Smiley Sans Oblique'), local('SmileySans-Oblique'), local('Smiley Sans'), local('AlimamaShuHeiTi'), local('HiraginoSansGB-W6'), local('Noto Sans CJK SC Bold');
      font-weight: 400 900;
      font-style: normal;
    }}

    /* LXGW WenKai (霞鹜文楷) — refined humanist literary Kai (OFL 1.1) */
    @font-face {{
      font-family: 'LXGWWenKai';
      src: local('LXGW WenKai'), local('LXGW WenKai Lite'), local('LXGWWenKai-Regular'), local('LXGWWenKai-Medium'), local('Kaiti SC'), local('STKaiti'), local('Noto Serif CJK SC');
      font-weight: 400 700;
      font-style: normal;
    }}

    /* Zhuque Fangsong — literary editorial Fangsong (OFL 1.1) */
    @font-face {{
      font-family: 'ZhuqueFangsong';
      src: local('ZhuqueFangsong-Regular'), local('Zhuque Fangsong (technical preview)'), local('STSongti-SC-Regular'), local('Noto Serif CJK SC'), local('NotoSerifCJKsc-Regular'), local('Source Han Serif SC'), local('FangSong'), local('SimSun');
      font-weight: 400 900;
      font-style: normal;
    }}

    /* Legacy compatibility aliases mapped to full 400..900 Alibaba PuHuiTi 3.0 & Serif */
    @font-face {{
      font-family: 'BrandDisplay';
      src: local('AlibabaPuHuiTi_3_75_SemiBold'), local('Alibaba PuHuiTi 3.0 75 SemiBold'), local('HiraginoSansGB-W6'), local('PingFangSC-Semibold'), local('Noto Sans CJK SC Bold'), local('NotoSansCJKsc-Bold'), local('Microsoft YaHei Bold');
      font-weight: 600;
      font-style: normal;
    }}
    @font-face {{
      font-family: 'BrandDisplay';
      src: {bold_cjk_700};
      font-weight: 700;
      font-style: normal;
    }}
    @font-face {{
      font-family: 'BrandDisplay';
      src: {heavy_cjk_800};
      font-weight: 800;
      font-style: normal;
    }}
    @font-face {{
      font-family: 'BrandDisplay';
      src: {heavy_cjk_900};
      font-weight: 900;
      font-style: normal;
    }}
    @font-face {{
      font-family: 'BrandSerif';
      src: local('STSongti-SC-Bold'), local('Songti SC Bold'), local('STSongti-SC-Black'), local('Noto Serif CJK SC Bold'), local('NotoSerifCJKsc-Bold'), local('Source Han Serif SC Bold'), local('SimSun');
      font-weight: 600 900;
      font-style: normal;
    }}
    @font-face {{
      font-family: 'BrandNumeric';
      src: local('SFProDisplay-Bold'), local('SFProDisplay-Semibold'), local('SF Pro Display Bold'), local('HelveticaNeue-Bold'), local('AlibabaPuHuiTi_3_85_Bold'), local('Alibaba PuHuiTi 3.0 85 Bold'), local('Segoe UI Bold'), local('Noto Sans Bold');
      font-weight: 600 700;
      font-style: normal;
    }}
    @font-face {{
      font-family: 'BrandNumeric';
      src: local('SFProDisplay-Black'), local('SFProDisplay-Heavy'), local('SF Pro Display Black'), local('SF Pro Display Heavy'), local('Arial Black'), local('HelveticaNeue-CondensedBlack'), local('AlibabaPuHuiTi_3_105_Heavy'), local('Alibaba PuHuiTi 3.0 105 Heavy'), local('AlibabaPuHuiTi_3_115_Black'), local('Alibaba PuHuiTi 3.0 115 Black'), local('Noto Sans Black'), local('Segoe UI Black');
      font-weight: 800 900;
      font-style: normal;
    }}
    @font-face {{
      font-family: 'BrandSans';
      src: local('AlibabaPuHuiTi_3_55_Regular'), local('Alibaba PuHuiTi 3.0 55 Regular'), local('PingFangSC-Regular'), local('HiraginoSansGB-W3'), local('Noto Sans CJK SC'), local('NotoSansCJKsc-Regular'), local('Microsoft YaHei');
      font-weight: 400;
      font-style: normal;
    }}
    @font-face {{
      font-family: 'BrandSans';
      src: local('AlibabaPuHuiTi_3_65_Medium'), local('Alibaba PuHuiTi 3.0 65 Medium'), local('PingFangSC-Medium'), local('HiraginoSansGB-W3'), local('Noto Sans CJK SC Medium'), local('NotoSansCJKsc-Medium'), local('Microsoft YaHei');
      font-weight: 500;
      font-style: normal;
    }}
    @font-face {{
      font-family: 'BrandSans';
      src: local('AlibabaPuHuiTi_3_75_SemiBold'), local('Alibaba PuHuiTi 3.0 75 SemiBold'), local('HiraginoSansGB-W6'), local('PingFangSC-Semibold'), local('Noto Sans CJK SC Bold'), local('NotoSansCJKsc-Bold'), local('Microsoft YaHei Bold');
      font-weight: 600;
      font-style: normal;
    }}
    @font-face {{
      font-family: 'BrandSans';
      src: {bold_cjk_700};
      font-weight: 700;
      font-style: normal;
    }}
    @font-face {{
      font-family: 'BrandSans';
      src: {heavy_cjk_900};
      font-weight: 800 900;
      font-style: normal;
    }}"""

    if style in ("editorial-tech", "editorial-serif"):
        # 高级双字体强对比：人文锐利衬线大标 × 现代无衬线正文 × 工业精密等宽数字
        display_stack = "'Georgia', 'Fraunces', 'Noto Serif SC', 'Source Han Serif SC', 'BrandSerif', 'STSongti-SC-Bold', 'Songti SC', serif"
        body_stack = "'Segoe UI', 'Plus Jakarta Sans', 'Noto Sans SC', 'MiSans', 'AlibabaPuHuiTi3', 'BrandSans', 'PingFang SC', 'Microsoft YaHei', sans-serif"
        num_stack = "'Bahnschrift', 'DIN Alternate', 'Space Grotesk', 'Noto Sans SC', 'BrandNumeric', 'Microsoft YaHei', sans-serif"
        mono_stack = "'JetBrains Mono', 'IBM Plex Mono', 'Consolas', 'SFMono-Regular', Menlo, monospace"
    elif style == "tech":
        display_stack = "'Bahnschrift', 'Space Grotesk', 'Noto Sans SC', 'MiSans', 'AlibabaPuHuiTi3', 'BrandDisplay', 'PingFang SC', 'Hiragino Sans GB', 'Microsoft YaHei', sans-serif"
        body_stack = "'Segoe UI', 'Plus Jakarta Sans', 'Noto Sans SC', 'MiSans', 'AlibabaPuHuiTi3', 'BrandSans', 'PingFang SC', 'Hiragino Sans GB', 'Microsoft YaHei', sans-serif"
        num_stack = "'Bahnschrift', 'DIN Alternate', 'Space Grotesk', 'Noto Sans SC', 'BrandNumeric', 'Microsoft YaHei', sans-serif"
        mono_stack = "'JetBrains Mono', 'IBM Plex Mono', 'Consolas', 'SFMono-Regular', Menlo, monospace"
    elif style == "serif":
        display_stack = "'Fraunces', 'Source Han Serif CN VF', 'Noto Serif SC', 'Noto Serif CJK SC', 'BrandSerif', 'STSongti-SC-Bold', 'Songti SC', 'SimSun', Georgia, serif"
        body_stack = "'Plus Jakarta Sans', 'MiSans', 'AlibabaPuHuiTi3', 'BrandSans', 'PingFang SC', 'Noto Sans CJK SC', 'Microsoft YaHei', sans-serif"
        num_stack = "'Fraunces', 'Source Han Serif CN VF', 'Noto Serif SC', 'Noto Serif CJK SC', 'BrandNumeric', Georgia, serif"
        mono_stack = "'IBM Plex Mono', 'JetBrains Mono', 'SFMono-Regular', Menlo, Consolas, monospace"
    elif style == "editorial":
        display_stack = "'Instrument Serif', 'Zhuque Fangsong (technical preview)', 'ZhuqueFangsong', 'Source Han Serif CN VF', 'Noto Serif SC', 'Noto Serif CJK SC', 'BrandSerif', 'STSongti-SC-Regular', 'FangSong', Georgia, serif"
        body_stack = "'Plus Jakarta Sans', 'MiSans', 'AlibabaPuHuiTi3', 'BrandSans', 'PingFang SC', 'Noto Sans CJK SC', 'Microsoft YaHei', sans-serif"
        num_stack = "'Instrument Serif', 'Fraunces', 'Source Han Serif CN VF', 'Noto Serif SC', 'Noto Serif CJK SC', Georgia, serif"
        mono_stack = "'IBM Plex Mono', 'JetBrains Mono', 'SFMono-Regular', Menlo, Consolas, monospace"
    elif style == "poster":
        display_stack = "'Syne', 'Space Grotesk', 'Alimama ShuHeiTi', 'AlimamaShuHei', 'MiSans', 'AlibabaPuHuiTi3', 'BrandDisplay', 'Hiragino Sans GB', 'Noto Sans CJK SC', 'Microsoft YaHei', sans-serif"
        body_stack = "'Plus Jakarta Sans', 'MiSans', 'AlibabaPuHuiTi3', 'BrandSans', 'PingFang SC', 'Noto Sans CJK SC', 'Microsoft YaHei', sans-serif"
        num_stack = "'Space Grotesk', 'Alimama ShuHeiTi', 'AlimamaShuHei', 'MiSans', 'AlibabaPuHuiTi3', 'Microsoft YaHei', sans-serif"
        mono_stack = "'JetBrains Mono', 'IBM Plex Mono', 'SFMono-Regular', Menlo, Consolas, monospace"
    elif style == "kinetic":
        display_stack = "'Space Grotesk', 'Smiley Sans', 'SmileySans', 'Alimama ShuHeiTi', 'AlimamaShuHei', 'MiSans', 'Hiragino Sans GB', 'Noto Sans CJK SC', sans-serif"
        body_stack = "'Plus Jakarta Sans', 'MiSans', 'AlibabaPuHuiTi3', 'BrandSans', 'PingFang SC', 'Noto Sans CJK SC', 'Microsoft YaHei', sans-serif"
        num_stack = "'Space Grotesk', 'Smiley Sans', 'SmileySans', 'MiSans', sans-serif"
        mono_stack = "'JetBrains Mono', 'IBM Plex Mono', 'SFMono-Regular', Menlo, Consolas, monospace"
    elif style == "wenkai":
        display_stack = "'Fraunces', 'LXGW WenKai Lite', 'LXGWWenKai', 'LXGW WenKai', 'Source Han Serif CN VF', 'Noto Serif SC', Georgia, serif"
        body_stack = "'Plus Jakarta Sans', 'LXGW WenKai Lite', 'LXGWWenKai', 'MiSans', 'PingFang SC', 'Noto Sans CJK SC', sans-serif"
        num_stack = "'Plus Jakarta Sans', 'LXGW WenKai Lite', 'LXGWWenKai', sans-serif"
        mono_stack = "'IBM Plex Mono', 'JetBrains Mono', 'SFMono-Regular', Menlo, Consolas, monospace"
    else:  # 'sans' (default modern display + body)
        display_stack = "'Plus Jakarta Sans', 'MiSans', 'AlibabaPuHuiTi3', 'BrandDisplay', 'Noto Sans SC', 'Hiragino Sans GB', 'PingFang SC', 'Noto Sans CJK SC', 'Microsoft YaHei', sans-serif"
        body_stack = "'Plus Jakarta Sans', 'MiSans', 'AlibabaPuHuiTi3', 'BrandSans', 'Noto Sans SC', 'PingFang SC', 'Hiragino Sans GB', 'Noto Sans CJK SC', 'Microsoft YaHei', sans-serif"
        num_stack = "'Plus Jakarta Sans', 'MiSans', 'AlibabaPuHuiTi3', 'BrandNumeric', 'Noto Sans SC', 'Microsoft YaHei', sans-serif"
        mono_stack = "'JetBrains Mono', 'IBM Plex Mono', 'SFMono-Regular', Menlo, Consolas, monospace"

    return shared_faces, display_stack, body_stack, num_stack, mono_stack


def _build_header_html(header_cfg: dict[str, Any], slide_num: int, total_slides: int) -> str:
    """Render a pixel-locked <header class="slide-header"> when theme.header is configured."""
    logo_svg = (header_cfg.get("logo_svg") or "").strip()
    logo_src = (header_cfg.get("logo_src") or "").strip()
    brand_name = (header_cfg.get("brand_name") or "").strip()
    logo_h = int(header_cfg.get("logo_height") or 42)
    show_page_num = bool(header_cfg.get("show_page_num", True))

    left_parts: list[str] = []
    if logo_svg:
        left_parts.append(f'<span class="brand-logo-svg" style="height:{logo_h}px;">{logo_svg}</span>')
    elif logo_src:
        alt_txt = html_lib.escape(brand_name or "Logo", quote=True)
        src_txt = html_lib.escape(logo_src, quote=True)
        left_parts.append(f'<img class="brand-logo" src="{src_txt}" alt="{alt_txt}" style="height:{logo_h}px;" />')
    if brand_name:
        left_parts.append(f'<span class="brand-name">{html_lib.escape(brand_name)}</span>')

    left_html = f'<div class="brand-lockup">{"".join(left_parts)}</div>'
    if show_page_num:
        counter = f"{slide_num:02d} / {total_slides:02d}"
        right_html = f'<span class="page-num">{counter}</span>'
    else:
        right_html = ""

    return f'        <header class="slide-header">{left_html}{right_html}</header>'


_BAKED_REF_RE = re.compile(
    r"assets/reference/(?:s\d+|deck-2x2|overview[^\s\"'()]*)\.(?:png|jpe?g|webp)",
    re.IGNORECASE,
)


def find_baked_reference_embeds(text: str) -> list[str]:
    """Return any text-baked reference draft image paths embedded in HTML/CSS."""
    if not text:
        return []
    return sorted(set(_BAKED_REF_RE.findall(text)))


def lint_deck_html(html_text: str) -> list[str]:
    """Static guardrails matching verify_deck & tool runtime checks."""
    warnings: list[str] = []
    baked = find_baked_reference_embeds(html_text)
    if baked:
        warnings.append(
            f"Forbidden text-baked reference draft(s) embedded in HTML: {', '.join(baked)}. "
            "Restore slides into editable HTML text with clean assets/plates/ or assets/crops/ instead."
        )
    if "calc(100vw" in html_text or "calc(100vh" in html_text:
        warnings.append("Detected calc(100vw/100vh) in CSS; use JS fitStage() scaling instead.")
    if 'rel="icon"' not in html_text and "rel='icon'" not in html_text:
        warnings.append('Missing <link rel="icon" href="data:,">.')
    if "deck-stage" not in html_text:
        warnings.append("Missing .deck-stage container.")
    if "URLSearchParams" not in html_text:
        warnings.append("Missing ?slide=1..N URLSearchParams handler.")
    if "fetch(" in html_text:
        warnings.append("Avoid fetch() in web/index.html so file:// works without CORS errors.")
    for block in re.findall(r"@font-face\s*\{[^}]+\}", html_text, re.I | re.S):
        if re.search(r"font-weight\s*:\s*(?:700|800|900)", block):
            idx_pf = block.find("PingFangSC-Semibold")
            idx_hi = block.find("HiraginoSansGB-W6")
            if idx_pf != -1 and idx_hi != -1 and idx_pf < idx_hi:
                warnings.append(
                    "local('PingFangSC-Semibold') appears before local('HiraginoSansGB-W6') in heavy @font-face."
                )
                break
    return warnings


def _split_css_top_level(text: str, sep: str = ",") -> list[str]:
    """Split CSS text by `sep` outside strings, comments, and (...) / [...] groups."""
    parts: list[str] = []
    buf: list[str] = []
    n = len(text)
    i = 0
    paren = 0
    bracket = 0
    quote: str | None = None
    while i < n:
        ch = text[i]
        if quote:
            buf.append(ch)
            if ch == "\\" and i + 1 < n:
                i += 1
                buf.append(text[i])
            elif ch == quote:
                quote = None
            i += 1
            continue
        if ch == "/" and i + 1 < n and text[i + 1] == "*":
            end = text.find("*/", i + 2)
            if end == -1:
                buf.append(text[i:])
                break
            buf.append(text[i : end + 2])
            i = end + 2
            continue
        if ch in ("'", '"'):
            quote = ch
            buf.append(ch)
            i += 1
            continue
        if ch == "(":
            paren += 1
        elif ch == ")" and paren > 0:
            paren -= 1
        elif ch == "[":
            bracket += 1
        elif ch == "]" and bracket > 0:
            bracket -= 1
        elif ch == sep and paren == 0 and bracket == 0:
            parts.append("".join(buf))
            buf = []
            i += 1
            continue
        buf.append(ch)
        i += 1
    if buf or parts:
        parts.append("".join(buf))
    return parts


_ALREADY_SCOPED_RE = re.compile(
    r"^(?:section)?\.slide\s*\[\s*data-slide\s*=|^:root\b|^html\b|^body\b",
    re.IGNORECASE,
)
_LEADING_SLIDE_SELF_RE = re.compile(
    r"^(?:section)?\.slide(?=$|[\s:.\[>+~])",
    re.IGNORECASE,
)
_NESTABLE_AT_RULE_RE = re.compile(r"^@(?:media|supports|container|layer)\b", re.IGNORECASE)


def _scope_selector_list(selector_text: str, scope: str) -> str:
    scoped: list[str] = []
    for raw_sel in _split_css_top_level(selector_text, ","):
        sel = raw_sel.strip()
        if not sel:
            continue
        if _ALREADY_SCOPED_RE.match(sel):
            scoped.append(sel)
        elif _LEADING_SLIDE_SELF_RE.match(sel):
            scoped.append(_LEADING_SLIDE_SELF_RE.sub(scope, sel, count=1))
        else:
            scoped.append(f"{scope} {sel}")
    return ", ".join(scoped) if scoped else selector_text.strip()


def scope_slide_css(css_text: str, slide_pos: int) -> str:
    """Scope per-slide CSS rules under `.slide[data-slide="<slide_pos>"]` to prevent cross-slide collisions.

    Preserves `@keyframes` / `@font-face` / already-scoped selectors, rewrites `.slide` self-rules
    to `.slide[data-slide="<slide_pos>"]`, and recursively scopes `@media` / `@supports` blocks.
    """
    src = (css_text or "").strip()
    if not src:
        return ""
    scope = f'.slide[data-slide="{int(slide_pos)}"]'

    def _transform(text: str) -> str:
        out: list[str] = []
        n = len(text)
        i = 0
        while i < n:
            # Preserve whitespace
            ws_start = i
            while i < n and text[i].isspace():
                i += 1
            if i > ws_start:
                out.append(text[ws_start:i])
            if i >= n:
                break
            # Preserve comments
            if text[i] == "/" and i + 1 < n and text[i + 1] == "*":
                end = text.find("*/", i + 2)
                if end == -1:
                    out.append(text[i:])
                    break
                out.append(text[i : end + 2])
                i = end + 2
                continue
            # Read prelude until '{' or ';' (respecting strings/comments)
            prelude_start = i
            quote: str | None = None
            brace_pos = -1
            semi_pos = -1
            while i < n:
                ch = text[i]
                if quote:
                    if ch == "\\" and i + 1 < n:
                        i += 2
                        continue
                    if ch == quote:
                        quote = None
                    i += 1
                    continue
                if ch == "/" and i + 1 < n and text[i + 1] == "*":
                    end = text.find("*/", i + 2)
                    i = n if end == -1 else end + 2
                    continue
                if ch in ("'", '"'):
                    quote = ch
                    i += 1
                    continue
                if ch == "{":
                    brace_pos = i
                    i += 1
                    break
                if ch == ";":
                    semi_pos = i
                    i += 1
                    break
                i += 1
            if semi_pos != -1:
                out.append(text[prelude_start : semi_pos + 1])
                continue
            if brace_pos == -1:
                out.append(text[prelude_start:])
                break
            prelude = text[prelude_start:brace_pos].strip()
            # Find matching closing '}'
            depth = 1
            body_start = brace_pos + 1
            quote = None
            while i < n and depth > 0:
                ch = text[i]
                if quote:
                    if ch == "\\" and i + 1 < n:
                        i += 2
                        continue
                    if ch == quote:
                        quote = None
                    i += 1
                    continue
                if ch == "/" and i + 1 < n and text[i + 1] == "*":
                    end = text.find("*/", i + 2)
                    i = n if end == -1 else end + 2
                    continue
                if ch in ("'", '"'):
                    quote = ch
                    i += 1
                    continue
                if ch == "{":
                    depth += 1
                elif ch == "}":
                    depth -= 1
                    if depth == 0:
                        break
                i += 1
            body_end = i
            if i < n and text[i] == "}":
                i += 1
            body = text[body_start:body_end]
            if prelude.startswith("@"):
                if _NESTABLE_AT_RULE_RE.match(prelude):
                    out.append(f"{prelude} {{{_transform(body)}}}")
                else:
                    out.append(f"{prelude} {{{body}}}")
            else:
                scoped_sel = _scope_selector_list(prelude, scope)
                out.append(f"{scoped_sel} {{{body}}}")
        return "".join(out)

    return _transform(src)


_SLIDE_META_COMMENT_RE = re.compile(r"^\s*<!--\s*slide\s*:\s*(\{.*?\})\s*-->", re.IGNORECASE | re.DOTALL)
_STYLE_TAG_RE = re.compile(r"<style\b[^>]*>(.*?)</style>", re.IGNORECASE | re.DOTALL)
_OUTER_SECTION_RE = re.compile(
    r"^\s*<section\b([^>]*)>(.*)</section>\s*$",
    re.IGNORECASE | re.DOTALL,
)
_HTML_ATTR_RE = re.compile(r'([a-zA-Z0-9_-]+)\s*=\s*(?:"([^"]*)"|\'([^\']*)\')')


def parse_slide_fragment_html(text: str, default_slide_number: int = 1) -> dict[str, Any]:
    """Parse a single-slide `.html` fragment file into a standard slide dict.

    Supports optional leading `<!-- slide: {"bg": "#...", "bg_image": "..."} -->` JSON metadata,
    one or more `<style>...</style>` blocks (extracted into `css`), and either raw inner HTML
    or a single `<section data-slide="..." data-bg="...">...</section>` wrapper.
    """
    meta: dict[str, Any] = {}
    working = text or ""

    m_meta = _SLIDE_META_COMMENT_RE.match(working)
    if m_meta:
        try:
            parsed = json.loads(m_meta.group(1))
            if isinstance(parsed, dict):
                meta.update(parsed)
        except json.JSONDecodeError as exc:
            raise ValueError(f"Invalid <!-- slide: {{...}} --> JSON metadata: {exc}") from exc
        working = working[m_meta.end() :]

    css_parts: list[str] = []

    def _collect_style(match: re.Match[str]) -> str:
        block = (match.group(1) or "").strip()
        if block:
            css_parts.append(block)
        return ""

    working = _STYLE_TAG_RE.sub(_collect_style, working).strip()

    m_sec = _OUTER_SECTION_RE.match(working)
    if m_sec:
        attrs_raw = m_sec.group(1) or ""
        attrs: dict[str, str] = {}
        for k, v1, v2 in _HTML_ATTR_RE.findall(attrs_raw):
            attrs[k.lower()] = v1 if v1 != "" else v2
        cls = attrs.get("class", "")
        if "slide" in cls.split() or "data-slide" in attrs or "data-bg" in attrs:
            if "slide_number" not in meta and attrs.get("data-slide", "").isdigit():
                meta["slide_number"] = int(attrs["data-slide"])
            if "bg" not in meta and attrs.get("data-bg"):
                meta["bg"] = attrs["data-bg"]
            if "bg_image" not in meta and "data-bg-image" in attrs:
                meta["bg_image"] = attrs["data-bg-image"]
            if "polarity" not in meta and attrs.get("data-polarity"):
                meta["polarity"] = attrs["data-polarity"]
            if "tier" not in meta and attrs.get("data-tier"):
                meta["tier"] = attrs["data-tier"]
            if "transition" not in meta and attrs.get("data-transition"):
                meta["transition"] = attrs["data-transition"]
            if "transition_dur" not in meta and attrs.get("data-transition-dur"):
                meta["transition_dur"] = attrs["data-transition-dur"]
            working = (m_sec.group(2) or "").strip()

    slide_num = int(meta.get("slide_number") or default_slide_number)
    result: dict[str, Any] = {**meta, "slide_number": slide_num}
    if css_parts:
        existing_css = str(result.get("css") or "").strip()
        joined_css = "\n\n".join(css_parts)
        result["css"] = f"{existing_css}\n\n{joined_css}".strip() if existing_css else joined_css
    result["html"] = working
    return result


def serialize_slide_fragment_html(slide: dict[str, Any]) -> str:
    """Serialize a slide fragment dict into a clean single-slide `.html` source file."""
    meta_keys = (
        "slide_number",
        "bg",
        "bg_image",
        "polarity",
        "tier",
        "include_header",
        "transition",
        "transition_dur",
    )
    meta = {k: slide[k] for k in meta_keys if k in slide and slide[k] is not None}
    parts: list[str] = []
    if meta:
        parts.append(f"<!-- slide: {json.dumps(meta, ensure_ascii=False)} -->")
    css = str(slide.get("css") or "").strip()
    if css:
        parts.append(f"<style>\n{css}\n</style>")
    html = str(slide.get("html") or "").strip()
    if html:
        parts.append(html)
    return "\n".join(parts) + "\n"


_CJK_CHAR_RE = re.compile(r"[\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff]")


class _VisibleTextExtractor(HTMLParser):
    _SKIP_TAGS = frozenset({"script", "style", "noscript", "template"})

    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self._skip_depth = 0
        self.chunks: list[str] = []

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        if tag.lower() in self._SKIP_TAGS:
            self._skip_depth += 1

    def handle_endtag(self, tag: str) -> None:
        if tag.lower() in self._SKIP_TAGS and self._skip_depth > 0:
            self._skip_depth -= 1

    def handle_data(self, data: str) -> None:
        if self._skip_depth == 0 and data:
            self.chunks.append(data)


def _extract_visible_html_text(raw_html: str) -> str:
    parser = _VisibleTextExtractor()
    parser.feed(raw_html)
    parser.close()
    return " ".join(parser.chunks)


def resolve_deck_lang(
    slides: list[dict[str, Any]],
    *,
    title: str | None = None,
    theme: dict[str, Any] | None = None,
    lang: str | None = None,
) -> str:
    """Resolve HTML document lang attribute: explicit value, theme.lang, or auto-detect ('zh-CN' if CJK text else 'en')."""
    raw_explicit = (lang or "").strip()
    if raw_explicit and raw_explicit.lower() != "auto":
        return raw_explicit
    theme_lang = str((theme or {}).get("lang") or "").strip()
    if theme_lang and theme_lang.lower() != "auto":
        return theme_lang

    samples: list[str] = []
    if title:
        samples.append(html_lib.unescape(str(title)))
    if isinstance(theme, dict) and theme.get("title"):
        samples.append(html_lib.unescape(str(theme["title"])))
    for sl in slides or []:
        if not isinstance(sl, dict):
            continue
        raw_html = str(sl.get("html") or "")
        if raw_html:
            samples.append(_extract_visible_html_text(raw_html))
    if _CJK_CHAR_RE.search("\n".join(samples)):
        return "zh-CN"
    return "en"



def _load_shell_asset(filename: str) -> str:
    """读取 engine/assets/ 下的前端 CSS/JS 静态资产并内联至单文件 deck.html。"""
    asset_path = Path(__file__).resolve().parents[1] / "assets" / filename
    return asset_path.read_text(encoding="utf-8")

def assemble_deck_html(
    slides: list[dict[str, Any]],
    theme: dict[str, Any] | None = None,
    title: str | None = None,
    *,
    ratio: str | None = None,
    width: int | None = None,
    height: int | None = None,
    lang: str | None = None,
) -> str:
    """Assemble a complete self-contained HTML presentation from per-slide fragments.

    Parameters
    ----------
    slides:
        Ordered list of slide fragment dicts:
          - slide_number (int, optional; defaults to 1..N)
          - bg (str, optional; CSS color or gradient, e.g. '#F4EFE3' or 'radial-gradient(...)')
          - bg_image (str | None, optional; relative/URL backdrop image path; '' explicitly disables theme.bg_image)
          - css (str, optional; per-slide CSS rules)
          - html (str; inner HTML markup for the slide)
          - tier (str, optional; e.g. 'T1'/'T2'/'T3'/'T4')
          - polarity (str, optional; 'light' or 'dark', auto-inferred from bg)
          - include_header (bool, optional; default True if theme.header is configured)
          - transition (str, optional; 'auto' | 'none' | 'fade' | 'push' | 'morph')
          - transition_dur (int, optional; transition duration in ms, 150..2000)
    theme:
        Optional theme dict:
          - title (str)
          - font_style ('sans' | 'serif', default 'sans')
          - motion ('none' | 'refined' | 'cinematic', default 'none' — static unless the user asks for motion)
          - polarity ('light' | 'dark', auto-inferred if omitted)
          - bg, ink, ink_muted, accent, surface, border (CSS color strings)
          - bg_image (str, optional; deck-wide default backdrop image path)
          - tokens (dict of extra CSS custom properties)
          - global_css (str; shared CSS injected after shell defaults)
          - wheel_navigation (bool; enable vertical wheel gestures for browser delivery)
          - header (dict; optional pixel-locked shared header config)
    title:
        Optional HTML <title> override.
    """
    if not slides:
        raise ValueError("slides must be a non-empty list of slide fragment objects.")

    # Hard guard: reject embedding text-baked Stage-1 reference drafts directly into editable HTML
    baked_hits: list[str] = []
    theme_bg_img = (theme or {}).get("bg_image")
    if isinstance(theme_bg_img, str):
        baked_hits.extend(find_baked_reference_embeds(theme_bg_img))
    for sl in slides:
        if isinstance(sl, dict):
            for field_name in ("bg_image", "css", "html"):
                val = sl.get(field_name)
                if isinstance(val, str):
                    baked_hits.extend(find_baked_reference_embeds(val))
    if baked_hits:
        uniq = ", ".join(sorted(set(baked_hits)))
        raise ValueError(
            f"Refusing to embed text-baked reference draft(s) ({uniq}) into web/index.html. "
            "Stage-1 reference images contain baked raster text and are NOT editable HTML slides. "
            "Extract clean illustrations with crop_asset.py into assets/crops/, generate text-free backdrops "
            "into assets/plates/, or render native editable HTML/CSS/SVG text and shapes."
        )

    theme_cfg: dict[str, Any] = dict(theme or {})
    canvas_w, canvas_h, ratio_str = resolve_canvas_dimensions(
        ratio=ratio, width=width, height=height, theme=theme_cfg
    )
    deck_title = (title or theme_cfg.get("title") or "Presentation").strip()
    font_style = str(theme_cfg.get("font_style") or "sans").strip().lower()
    motion_preset = str(theme_cfg.get("motion") or "none").strip().lower()
    wheel_navigation = theme_cfg.get("wheel_navigation") is True
    if motion_preset not in ("none", "refined", "cinematic"):
        motion_preset = "none"

    # Sort slides by slide_number if explicitly provided, otherwise keep input order
    normalized_slides: list[dict[str, Any]] = []
    for idx, raw in enumerate(slides, start=1):
        if not isinstance(raw, dict):
            raise ValueError(f"slides[{idx - 1}] must be an object/dict.")
        s_num = int(raw.get("slide_number") or idx)
        normalized_slides.append({**raw, "slide_number": s_num})
    normalized_slides.sort(key=lambda s: s["slide_number"])

    # Re-index sequentially 1..N if needed while preserving explicit ordering
    total_slides = len(normalized_slides)
    _mk_root = Path(__file__).resolve().parents[2] / "scripts"
    if str(_mk_root) not in sys.path:
        sys.path.insert(0, str(_mk_root))
    from motion_kit.palette import CURATED_PALETTES, build_aesthetic_palette, palette_to_css_vars

    raw_pal_name = str(theme_cfg.get("palette") or "").strip().lower()
    preset_pal_cfg: dict[str, str] = {}
    if raw_pal_name:
        if raw_pal_name not in CURATED_PALETTES:
            raise ValueError(
                f"未知的主题色板 {raw_pal_name!r}（支持：{', '.join(sorted(CURATED_PALETTES))}）"
            )
        preset_pal_cfg = CURATED_PALETTES[raw_pal_name]

    default_bg = str(theme_cfg.get("bg") or preset_pal_cfg.get("bg") or normalized_slides[0].get("bg") or "#F6F2EA").strip()
    default_bg_hex = _extract_solid_hex(default_bg, "#F6F2EA")
    default_bg_image = str(theme_cfg.get("bg_image") or "").strip()
    default_polarity = str(theme_cfg.get("polarity") or preset_pal_cfg.get("polarity") or _infer_polarity(default_bg_hex)).strip().lower()
    if default_polarity not in ("light", "dark"):
        default_polarity = _infer_polarity(default_bg_hex)

    default_ink = str(theme_cfg.get("ink") or preset_pal_cfg.get("ink") or ("#1D1916" if default_polarity == "light" else "#F3EFE7")).strip()
    default_ink_muted = str(
        theme_cfg.get("ink_muted") or ("#5C564E" if default_polarity == "light" else "#A7A096")
    ).strip()
    default_accent = str(theme_cfg.get("accent") or preset_pal_cfg.get("accent") or "#B84A27").strip()
    default_surface = str(
        theme_cfg.get("surface") or ("rgba(255, 255, 255, 0.78)" if default_polarity == "light" else "rgba(255, 255, 255, 0.06)")
    ).strip()
    default_border = str(
        theme_cfg.get("border") or ("rgba(26, 31, 28, 0.14)" if default_polarity == "light" else "rgba(255, 255, 255, 0.14)")
    ).strip()

    font_face_css, display_stack, body_stack, num_stack, mono_stack = _build_font_faces(font_style)

    # OKLCH 美学色阶与语义令牌自动注入（纯标准库，python -S 环境下同样 100% 保真生效）
    _pal = build_aesthetic_palette(default_accent, default_polarity, default_bg_hex)
    palette_css_block = "\n" + palette_to_css_vars(_pal)

    # Extra CSS tokens
    extra_token_lines: list[str] = []
    raw_tokens = theme_cfg.get("tokens")
    if isinstance(raw_tokens, dict):
        for k, v in raw_tokens.items():
            key = str(k).strip()
            if not key:
                continue
            if not key.startswith("--"):
                key = f"--{key}"
            extra_token_lines.append(f"      {key}: {v};")
    extra_tokens_block = ("\n" + "\n".join(extra_token_lines)) if extra_token_lines else ""

    # Header geometry overrides
    header_cfg = theme_cfg.get("header") if isinstance(theme_cfg.get("header"), dict) else None
    hdr_top = int(header_cfg.get("top", 56)) if header_cfg else 56
    hdr_left = int(header_cfg.get("left", 112)) if header_cfg else 112
    hdr_right = int(header_cfg.get("right", 112)) if header_cfg else 112
    hdr_color = str(header_cfg.get("color") or "var(--ink)") if header_cfg else "var(--ink)"
    hdr_page_color = str(header_cfg.get("page_num_color") or "var(--ink-muted)") if header_cfg else "var(--ink-muted)"

    global_css = (theme_cfg.get("global_css") or "").strip()

    per_slide_css_blocks: list[str] = []
    slide_sections: list[str] = []

    for pos, slide in enumerate(normalized_slides, start=1):
        slide_bg = str(slide.get("bg") or default_bg).strip()
        slide_bg_hex = _extract_solid_hex(slide_bg, default_bg_hex)
        if "bg_image" in slide and slide["bg_image"] is not None:
            slide_bg_image = str(slide["bg_image"]).strip()
        else:
            slide_bg_image = default_bg_image

        slide_polarity = str(slide.get("polarity") or _infer_polarity(slide_bg_hex, default_polarity)).strip().lower()
        slide_tier = str(slide.get("tier") or "").strip()
        slide_transition = str(slide.get("transition") or "auto").strip().lower()
        if slide_transition not in ("auto", "none", "fade", "push", "push-up", "wipe", "zoom", "prism", "morph", "morph-char", "morph-word", "blinds", "blinds-vert", "blinds-horz"):
            slide_transition = "auto"
        raw_dur = slide.get("transition_dur")
        slide_transition_dur: int | None = None
        if raw_dur is not None and str(raw_dur).strip() != "":
            try:
                slide_transition_dur = max(150, min(2500, int(float(raw_dur))))
            except (TypeError, ValueError):
                slide_transition_dur = None
        slide_css = (slide.get("css") or "").strip()
        slide_html = (slide.get("html") or "").strip()

        if slide_css:
            scoped_css = scope_slide_css(slide_css, pos)
            per_slide_css_blocks.append(f"    /* --- Slide {pos} --- */\n{scoped_css}")

        header_snippet = ""
        include_header = slide.get("include_header", True)
        if header_cfg and include_header and "<header" not in slide_html.lower():
            header_snippet = _build_header_html(header_cfg, pos, total_slides) + "\n"

        active_cls = " is-active" if pos == 1 else ""
        tier_attr = f' data-tier="{html_lib.escape(slide_tier, quote=True)}"' if slide_tier else ""
        trans_attr = (
            f' data-transition="{html_lib.escape(slide_transition, quote=True)}"'
            if slide_transition != "auto"
            else ""
        )
        trans_dur_attr = f' data-transition-dur="{slide_transition_dur}"' if slide_transition_dur is not None else ""
        # Keep data-bg strictly as the solid fallback hex color so outer viewport letterbox never stretches artwork
        data_bg_attr = html_lib.escape(slide_bg_hex, quote=True)
        pol_attr = html_lib.escape(slide_polarity, quote=True)

        if slide_bg_image:
            escaped_url = _escape_css_url(slide_bg_image)
            bg_style = f"{slide_bg_hex} url('{escaped_url}') center / cover no-repeat"
        else:
            bg_style = slide_bg
        bg_style_attr = _escape_double_quoted_attr(bg_style)

        slide_id_raw = str(slide.get("slide_id") or slide.get("id") or f"slide-{pos:02d}").strip()
        slide_id_attr = html_lib.escape(slide_id_raw, quote=True)
        section = (
            f'      <section class="slide{active_cls}" data-slide="{pos}" data-slide-id="{slide_id_attr}" '
            f'data-bg="{data_bg_attr}" data-polarity="{pol_attr}"{tier_attr}{trans_attr}{trans_dur_attr} '
            f'style="background: {bg_style_attr};">\n'
            f"{header_snippet}"
            f"{slide_html}\n"
            f"      </section>"
        )
        slide_sections.append(section)

    global_css_section = f"\n    /* === Theme Global CSS === */\n{global_css}\n" if global_css else ""
    slides_css_section = ("\n    /* === Per-Slide CSS === */\n" + "\n\n".join(per_slide_css_blocks) + "\n") if per_slide_css_blocks else ""
    sections_html = "\n".join(slide_sections)
    glass_css = glass_js = glass_activate = ""
    if re.search(r"\bdata-yf-glass\s*=", sections_html, re.I):
        assets = Path(__file__).resolve().parents[2] / "assets"
        glass_css = (assets / "liquid-glass.css").read_text(encoding="utf-8") + "\n"
        if re.search(r"<img\b[^>]*\sdata-yf-glass-backdrop\b", sections_html, re.I):
            glass_js = (assets / "liquid-glass.js").read_text(encoding="utf-8") + "\n"
            glass_activate = "        enhanceGlass(active);\n"
    escaped_title = html_lib.escape(deck_title)
    escaped_bg = html_lib.escape(default_bg_hex, quote=True)
    resolved_lang = resolve_deck_lang(slides, title=deck_title, theme=theme_cfg, lang=lang)
    escaped_lang = html_lib.escape(resolved_lang, quote=True)

    shell_css = _load_shell_asset("deck_shell.css")
    shell_js = _load_shell_asset("deck_shell.js")
    wheel_nav_json = json.dumps(wheel_navigation)
    return f"""<!DOCTYPE html>
<html lang="{escaped_lang}">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>{escaped_title}</title>
  <link rel="icon" href="data:," />
  <style>
{font_face_css}

    :root {{
      --font-display: {display_stack};
      --font-serif: 'Fraunces', 'Noto Serif SC', 'BrandSerif', 'STSongti-SC-Bold', 'Songti SC', Georgia, serif;
      --font-editorial: 'Instrument Serif', 'ZhuqueFangsong', 'Noto Serif SC', Georgia, serif;
      --font-poster: 'Space Grotesk', 'Syne', 'AlimamaShuHei', 'AlibabaPuHuiTi3', sans-serif;
      --font-num: {num_stack};
      --font-sans: {body_stack};
      --font-mono: {mono_stack};
      /* 真实投影字号 Typography Tokens（1920x1080 下 1px=0.5pt，保证 PPTX 正文 >=14pt 硬下限） */
      --t-micro: 22px;
      --t-body: 28px;
      --t-lead: 32px;
      --t-h3: 38px;
      --t-h2: 58px;
      --t-h1: 78px;
      --t-hero: 108px;
      /* 8px 空间模数与页边距基准（保持跨页视觉基准线稳定，减少排版漂移） */
      --sp-1: 8px;
      --sp-2: 16px;
      --sp-3: 24px;
      --sp-4: 32px;
      --sp-5: 40px;
      --sp-6: 48px;
      --sp-7: 56px;
      --sp-8: 64px;
      --margin-x: 96px;
      --margin-y: 72px;
      /* 同心圆角法则（Concentric Radius：内圆角 = 外圆角 - 内边距，消灭嵌套月牙缝） */
      --r-outer: 16px;
      --r-pad: 12px;
      --r-inner: max(0px, calc(var(--r-outer) - var(--r-pad)));
      /* Apple HIG 精密缓动、双层接触柔影与发丝分隔线 */
      --ease-spring: cubic-bezier(0.32, 0.72, 0, 1);
      --ease-out-quart: cubic-bezier(0.25, 1, 0.5, 1);
      --hairline: rgba(0, 0, 0, 0.08);
      --shadow-card: 0 1px 2px rgba(0, 0, 0, 0.04), 0 8px 24px rgba(0, 0, 0, 0.05);
      --shadow-panel: 0 1px 3px rgba(0, 0, 0, 0.05), 0 14px 40px rgba(0, 0, 0, 0.06);
      --shadow-overlay: 0 2px 8px rgba(0, 0, 0, 0.10), 0 30px 80px rgba(0, 0, 0, 0.24);
      --bg: {default_bg};
      --ink: {default_ink};
      --ink-muted: {default_ink_muted};
      --accent: {default_accent};
      --surface: {default_surface};
      --border: {default_border};
      --deck-bg-hex: {default_bg_hex};
      --canvas-w: {canvas_w}px;
      --canvas-h: {canvas_h}px;
      --hdr-top: {hdr_top}px;
      --hdr-left: {hdr_left}px;
      --hdr-right: {hdr_right}px;
      --hdr-color: {hdr_color};
      --hdr-page-color: {hdr_page_color};{palette_css_block}{extra_tokens_block}
    }}
{shell_css}{glass_css}{global_css_section}{slides_css_section}  </style>
</head>
<body data-polarity="{default_polarity}" data-bg="{escaped_bg}" data-motion="{motion_preset}" data-ratio="{ratio_str}" data-canvas="{canvas_w}x{canvas_h}">
  <main class="deck-viewport">
    <div class="deck-stage" id="deck-stage">
{sections_html}
    </div>
  </main>

  <div class="deck-tapzones" id="deck-tapzones" aria-hidden="true">
    <div class="deck-tapzone deck-tapzone--prev" id="deck-tap-prev"></div>
    <div class="deck-tapzone deck-tapzone--mid"></div>
    <div class="deck-tapzone deck-tapzone--next" id="deck-tap-next"></div>
  </div>

  <nav class="deck-controls" id="deck-controls" aria-label="Slide navigation">
    <button type="button" id="deck-prev" aria-label="Previous slide">&#8592;</button>
    <span class="ctrl-counter" id="deck-counter">01 / {total_slides:02d}</span>
    <button type="button" id="deck-next" aria-label="Next slide">&#8594;</button>
  </nav>

  <script>
    window.__YF_SHELL_CONFIG__ = {{ canvasW: {canvas_w}, canvasH: {canvas_h}, wheelNav: {wheel_nav_json} }};
{glass_js}{shell_js}
  </script>
</body>
</html>
"""


def compose_deck_file(
    slides: list[dict[str, Any]],
    out_path: Path,
    theme: dict[str, Any] | None = None,
    title: str | None = None,
    *,
    ratio: str | None = None,
    width: int | None = None,
    height: int | None = None,
    lang: str | None = None,
) -> dict[str, Any]:
    """Assemble and write web/index.html, returning a structured summary with lint warnings."""
    canvas_w, canvas_h, ratio_str = resolve_canvas_dimensions(
        ratio=ratio, width=width, height=height, theme=theme
    )
    resolved_lang = resolve_deck_lang(slides, title=title, theme=theme, lang=lang)
    html_text = assemble_deck_html(
        slides=slides, theme=theme, title=title, ratio=ratio, width=width, height=height, lang=resolved_lang
    )
    out_abs = out_path.resolve()
    out_abs.parent.mkdir(parents=True, exist_ok=True)
    out_abs.write_text(html_text, encoding="utf-8")
    return {
        "ok": True,
        "out": str(out_abs),
        "slide_count": len(slides),
        "lang": resolved_lang,
        "canvas": {"width": canvas_w, "height": canvas_h, "ratio": ratio_str},
        "bytes": out_abs.stat().st_size,
        "lines": len(html_text.splitlines()),
        "warnings": lint_deck_html(html_text),
    }


def _load_slides_from_dir(slides_dir: Path) -> list[dict[str, Any]]:
    candidates = [
        p
        for p in sorted(slides_dir.iterdir(), key=lambda x: x.name.lower())
        if p.is_file()
        and not p.name.startswith(".")
        and p.name.lower() != "index.html"
        and p.suffix.lower() in (".html", ".htm", ".json")
    ]
    by_number: dict[int, tuple[float, int, dict[str, Any]]] = {}
    for idx, f in enumerate(candidates, start=1):
        m = re.search(r"(\d+)", f.stem)
        default_num = int(m.group(1)) if m else idx
        if f.suffix.lower() == ".json":
            obj = json.loads(f.read_text(encoding="utf-8"))
            if not isinstance(obj, dict):
                raise ValueError(f"{f} must contain a JSON object for one slide fragment.")
            if "slide_number" not in obj:
                obj["slide_number"] = default_num
            else:
                obj["slide_number"] = int(obj["slide_number"])
        else:
            obj = parse_slide_fragment_html(f.read_text(encoding="utf-8"), default_slide_number=default_num)
        s_num = int(obj["slide_number"])
        mtime = f.stat().st_mtime
        # If both s1.json and s1.html exist, keep the newest file (preferring .html on equal mtime)
        pref = 1 if f.suffix.lower() in (".html", ".htm") else 0
        prev = by_number.get(s_num)
        if prev is None or (mtime, pref) >= (prev[0], prev[1]):
            by_number[s_num] = (mtime, pref, obj)
    return [by_number[k][2] for k in sorted(by_number.keys())]


def assemble_from_slides_dir(
    slides_dir: Path,
    out_path: Path,
    *,
    theme_path: Path | None = None,
    title: str | None = None,
    ratio: str | None = None,
    width: int | None = None,
    height: int | None = None,
    lang: str | None = None,
) -> dict[str, Any]:
    """Load per-slide `.html`/`.json` files from `slides_dir` + optional `theme.json` and assemble `out_path`."""
    slides_dir_abs = Path(slides_dir).resolve()
    if not slides_dir_abs.is_dir():
        raise FileNotFoundError(f"Slides directory not found: {slides_dir}")
    slides = _load_slides_from_dir(slides_dir_abs)
    if not slides:
        raise ValueError(f"No slide fragments found in {slides_dir}")
    theme: dict[str, Any] = {}
    if theme_path is not None:
        tp = Path(theme_path)
        if tp.is_file():
            loaded = json.loads(tp.read_text(encoding="utf-8"))
            if isinstance(loaded, dict):
                theme = loaded
    return compose_deck_file(
        slides=slides,
        out_path=out_path,
        theme=theme,
        title=title,
        ratio=ratio,
        width=width,
        height=height,
        lang=lang,
    )


def main() -> int:
    configure_utf8_stdio()
    parser = argparse.ArgumentParser(
        description="Assemble a seamless HTML presentation (16:9, 3:4, 9:16, 1:1) from compact per-slide fragments."
    )
    parser.add_argument("--input", type=str, default=None, help="JSON file with {title?, ratio?, lang?, theme?, slides:[...]} (or '-' for stdin)")
    parser.add_argument("--slides-dir", type=Path, default=None, help="Directory of per-slide JSON fragments (s1.json..sN.json)")
    parser.add_argument("--theme", type=Path, default=None, help="Optional theme JSON file when using --slides-dir")
    parser.add_argument("--title", type=str, default=None, help="Optional HTML <title> override")
    parser.add_argument(
        "--lang",
        type=str,
        default="auto",
        help="HTML document lang attribute (default: auto -> 'zh-CN' if CJK text detected else 'en', or explicit e.g. 'en', 'zh-CN')",
    )
    parser.add_argument("--ratio", "--aspect-ratio", dest="ratio", type=str, default=None, help="Canvas aspect ratio: 16:9 (default), 3:4, 9:16, 1:1, or WxH")
    parser.add_argument("--width", type=int, default=None, help="Explicit canvas width override (px)")
    parser.add_argument("--height", type=int, default=None, help="Explicit canvas height override (px)")
    parser.add_argument("--out", type=Path, required=True, help="Output HTML path (e.g. web/index.html)")
    parser.add_argument("--json", action="store_true", help="Print JSON summary to stdout")
    args = parser.parse_args()

    theme: dict[str, Any] = {}
    slides: list[dict[str, Any]] = []
    title: str | None = args.title
    payload_ratio: str | None = None
    payload_w: int | None = None
    payload_h: int | None = None
    payload_lang: str | None = None

    if args.input:
        raw_text = sys.stdin.read() if args.input == "-" else Path(args.input).read_text(encoding="utf-8")
        payload = json.loads(raw_text)
        if isinstance(payload, list):
            slides = payload
        elif isinstance(payload, dict):
            slides = list(payload.get("slides") or [])
            theme = dict(payload.get("theme") or {})
            if not title and payload.get("title"):
                title = str(payload["title"])
            if payload.get("lang"):
                payload_lang = str(payload["lang"])
            if payload.get("ratio") or payload.get("aspect_ratio"):
                payload_ratio = str(payload.get("ratio") or payload.get("aspect_ratio"))
            canvas_field = payload.get("canvas")
            if isinstance(canvas_field, dict):
                if canvas_field.get("width") and canvas_field.get("height"):
                    payload_w = int(canvas_field["width"])
                    payload_h = int(canvas_field["height"])
                if not payload_ratio and canvas_field.get("ratio"):
                    payload_ratio = str(canvas_field["ratio"])
            elif isinstance(canvas_field, str) and not payload_ratio:
                payload_ratio = canvas_field
        else:
            print("Error: --input JSON must be an object or array of slides.", file=sys.stderr)
            return 2
    elif args.slides_dir:
        if not args.slides_dir.is_dir():
            print(f"Error: slides directory not found: {args.slides_dir}", file=sys.stderr)
            return 2
        slides = _load_slides_from_dir(args.slides_dir)
        if args.theme and args.theme.is_file():
            theme = json.loads(args.theme.read_text(encoding="utf-8"))
    else:
        print("Error: provide either --input or --slides-dir.", file=sys.stderr)
        return 2

    if not slides:
        print("Error: no slide fragments found.", file=sys.stderr)
        return 2

    effective_lang = args.lang if (args.lang and args.lang.strip().lower() != "auto") else payload_lang
    res = compose_deck_file(
        slides=slides,
        out_path=args.out,
        theme=theme,
        title=title,
        ratio=args.ratio or payload_ratio,
        width=args.width if args.width is not None else payload_w,
        height=args.height if args.height is not None else payload_h,
        lang=effective_lang,
    )
    if args.json:
        print(json.dumps(res, ensure_ascii=False, indent=2))
    else:
        print(f"deck_shell: ok={res['ok']} slides={res['slide_count']} out={res['out']} ({res['lines']} lines)")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
