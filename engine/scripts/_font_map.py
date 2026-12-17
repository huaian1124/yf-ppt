"""跨平台中英文字体映射、Windows 真字体茎匹配、展示字距与 TextRun 合并（由 html_to_pptx 拆出）。"""
from __future__ import annotations

import os
from pathlib import Path
import re
import sys
from typing import Any

from lxml import etree
from pptx.oxml.ns import qn

PT_PER_PX = 0.5

_EXPLICIT_SANS_FONTS: dict[str, str] = {
    "arial": "Arial",
    "segoe ui": "Segoe UI",
    "bahnschrift": "Bahnschrift",
    "din alternate": "DIN Alternate",
    "dengxian": "DengXian",
    "calibri": "Calibri",
    "verdana": "Verdana",
    "tahoma": "Tahoma",
    "trebuchet ms": "Trebuchet MS",
    "helvetica": "Helvetica",
    "helvetica neue": "Helvetica Neue",
}

_EXPLICIT_SERIF_FONTS: dict[str, str] = {
    "times new roman": "Times New Roman",
    "georgia": "Georgia",
    "cambria": "Cambria",
}

_EXPLICIT_MONO_FONTS: dict[str, str] = {
    "consolas": "Consolas",
    "courier new": "Courier New",
}

_EXPLICIT_CJK_FONTS: dict[str, str] = {
    "simsun": "SimSun",
    "simhei": "SimHei",
    "kaiti": "KaiTi",
    "fangsong": "FangSong",
    "dengxian": "DengXian",
    "hyzhongheiti": "HYZhongHeiTi",
    "microsoft yahei": "Microsoft YaHei",
    "pingfang sc": "PingFang SC",
    "hiragino sans gb": "Hiragino Sans GB",
    "noto sans sc": "Noto Sans SC",
    "noto serif sc": "Noto Serif SC",
    "source han sans": "Source Han Sans",
    "source han sans sc": "Source Han Sans",
    "source han sans cn": "Source Han Sans",
    "source han serif": "Source Han Serif",
    "source han serif sc": "Source Han Serif",
    "source han serif cn": "Source Han Serif",
    "stsong": "STSong",
    "stsongti-sc-black": "STSongti-SC-Black",
    "songti sc": "Songti SC",
    "stheiti": "STHeiti",
    "stkaiti": "STKaiti",
    "misans": "MiSans",
    "harmonyos sans sc": "HarmonyOS Sans SC",
    "alibaba puhuiti 3.0": "Alibaba PuHuiTi 3.0",
}


_MACOS_ONLY_CJK: set[str] = {
    "hiragino sans gb",
    "pingfang sc",
    "stsongti-sc-black",
    "stsongti-sc-bold",
    "stsongti-sc-regular",
    "songti sc",
    "stheiti",
    "stkaiti",
}

_INSTALLED_FONT_CACHE: set[str] | None = None


def _installed_font_stems() -> set[str]:
    """轻量缓存本机已安装字体文件名（小写去分隔符），避免跨平台写入不存在的幽灵字体名。"""
    global _INSTALLED_FONT_CACHE
    h2p = sys.modules.get("html_to_pptx")
    if h2p is not None:
        override = getattr(h2p, "_INSTALLED_FONT_CACHE", None)
        if override is not None:
            return override
    if _INSTALLED_FONT_CACHE is not None:
        return _INSTALLED_FONT_CACHE
    stems: set[str] = set()
    dirs = [Path("C:/Windows/Fonts"), Path.home() / "AppData/Local/Microsoft/Windows/Fonts"] if (
        sys.platform == "win32" or os.name == "nt"
    ) else [Path("/System/Library/Fonts"), Path("/Library/Fonts"), Path.home() / "Library/Fonts", Path("/usr/share/fonts")]
    for d in dirs:
        if not d.is_dir():
            continue
        try:
            for f in d.iterdir():
                if f.is_file():
                    stems.add(re.sub(r"[^a-z0-9]", "", f.stem.lower()))
        except OSError:
            continue
    _INSTALLED_FONT_CACHE = stems
    return stems


_LOCAL_FONT_STEM_ALIASES: dict[str, tuple[str, ...]] = {
    "microsoftyahei": ("msyh", "microsoftyahei"),
    "microsoftjhenghei": ("msjh", "microsoftjhenghei"),
    "dengxian": ("deng", "dengxian"),
    "notosanssc": ("notosanssc",),
    "notoserifsc": ("notoserifsc",),
    "notosanscjksc": ("notosanscjksc", "notosanscjk"),
    "notoserifcjksc": ("notoserifcjksc", "notoserifcjk"),
    "sourcehansanssc": ("sourcehansanssc", "sourcehansanscn"),
    "sourcehanserifsc": ("sourcehanserifsc", "sourcehanserifcn"),
}


def _has_local_font_hint(family: str) -> bool:
    key = re.sub(r"[^a-z0-9]", "", family.lower())
    if not key:
        return False
    stems = _installed_font_stems()
    if not stems:
        return True
    aliases = _LOCAL_FONT_STEM_ALIASES.get(key)
    if aliases:
        return any(any(alias in s for alias in aliases) for s in stems)
    return any(key in s for s in stems)


_EXPLICIT_CJK_PREFIXES: tuple[str, ...] = (
    "noto sans cjk",
    "noto serif cjk",
    "noto sans sc",
    "noto serif sc",
    "noto sans tc",
    "noto serif tc",
    "noto sans jp",
    "noto serif jp",
    "noto sans kr",
    "noto serif kr",
    "source han sans",
    "source han serif",
    "hiragino ",
    "pingfang ",
    "yu gothic",
    "yu mincho",
    "meiryo",
    "malgun gothic",
    "apple sd gothic",
    "microsoft yahei",
    "microsoft jhenghei",
    "nsimsun",
    "stfangsong",
    "wenquanyi",
    "lxgw",
    "alibaba puhuiti",
    "harmonyos sans",
)


def _find_explicit_cjk_font(tokens: list[str], resolved_profile: str = "cross-platform") -> str | None:
    """Return the first platform-valid explicit CJK font family name from a CSS font-family token list."""
    candidates: list[str] = []
    for raw_tok in tokens:
        low = raw_tok.lower()
        if resolved_profile == "windows" and low in _MACOS_ONLY_CJK:
            continue
        if low in _EXPLICIT_CJK_FONTS:
            candidates.append(_EXPLICIT_CJK_FONTS[low])
        elif any(low.startswith(pref) for pref in _EXPLICIT_CJK_PREFIXES):
            if resolved_profile == "windows" and low.startswith(("hiragino ", "pingfang ")):
                continue
            candidates.append(raw_tok)
        elif any("\u3040" <= ch <= "\u9fff" or "\uac00" <= ch <= "\ud7af" for ch in raw_tok):
            candidates.append(raw_tok)
    if not candidates:
        return None
    if resolved_profile == "windows":
        for cand in candidates:
            if _has_local_font_hint(cand):
                return cand
    return candidates[0]


def map_fonts(
    font_family_css: str,
    font_weight: int,
    *,
    font_profile: str = "auto",
) -> tuple[str, str, bool]:
    """Map CSS fontFamily + numeric fontWeight to cross-platform (latin_typeface, ea_typeface, bold)."""
    ff = (font_family_css or "").lower()
    bold = font_weight >= 600

    prof = (font_profile or "auto").strip().lower()
    if prof == "auto":
        if sys.platform == "win32" or os.name == "nt":
            resolved_profile = "windows"
        elif sys.platform == "darwin":
            resolved_profile = "macos"
        else:
            resolved_profile = "cross-platform"
    elif prof in ("windows", "macos", "cross-platform"):
        resolved_profile = prof
    else:
        resolved_profile = "cross-platform"

    tokens = [t.strip().strip("'\"").strip() for t in (font_family_css or "").split(",") if t.strip()]
    tokens_lower = [t.lower() for t in tokens]
    first_tok = tokens_lower[0] if tokens_lower else ""

    explicit_ea = _find_explicit_cjk_font(tokens, resolved_profile)

    # Preserve explicit standard cross-platform CSS fonts when listed first
    if first_tok in _EXPLICIT_MONO_FONTS:
        return _EXPLICIT_MONO_FONTS[first_tok], explicit_ea or "Microsoft YaHei", bold
    if first_tok in _EXPLICIT_SERIF_FONTS:
        default_serif_ea = (
            ("Noto Serif SC" if _has_local_font_hint("Noto Serif SC") else "SimSun")
            if resolved_profile == "windows"
            else ("SimSun" if resolved_profile == "cross-platform"
                  else ("STSongti-SC-Black" if font_weight >= 800 else "Songti SC"))
        )
        return _EXPLICIT_SERIF_FONTS[first_tok], explicit_ea or default_serif_ea, bold
    if first_tok == "arial black":
        return "Arial Black", explicit_ea or "Microsoft YaHei", True
    if first_tok in _EXPLICIT_SANS_FONTS:
        default_sans_ea = (
            "Noto Sans SC"
            if resolved_profile == "windows" and _has_local_font_hint("Noto Sans SC")
            else "Microsoft YaHei"
        )
        return _EXPLICIT_SANS_FONTS[first_tok], explicit_ea or default_sans_ea, bold

    # Check monospace
    if any(tok in ff for tok in ("menlo", "sf mono", "jetbrains mono", "fira code", "consolas", "courier new", "ui-monospace", "monospace")):
        ea_mono = explicit_ea or ("Noto Sans SC" if resolved_profile == "windows" and _has_local_font_hint("Noto Sans SC") else "Microsoft YaHei")
        if resolved_profile == "windows":
            return "Consolas", ea_mono, bold
        if resolved_profile == "cross-platform":
            return "Courier New", ea_mono, bold
        return "Menlo", ea_mono, bold

    # Check serif (ignore generic 'sans-serif' when checking for 'serif')
    ff_no_sans = ff.replace("sans-serif", "")
    if any(tok in ff_no_sans for tok in ("songti", "stsong", "georgia", "cambria", "fraunces", "instrument serif", "serif", "times", "simsun", "mincho", "fangsong", "wenkai")):
        if explicit_ea:
            return "Georgia", explicit_ea, bold
        if resolved_profile == "windows":
            ea_win = "Noto Serif SC" if _has_local_font_hint("Noto Serif SC") else "SimSun"
            return "Georgia", ea_win, bold
        if resolved_profile == "cross-platform":
            return "Georgia", "SimSun", bold
        ea = "STSongti-SC-Black" if font_weight >= 800 else "Songti SC"
        return "Georgia", ea, bold

    # Industrial / numeric display stack: prefer refined DIN-inspired Bahnschrift on Windows instead of clunky Arial Black
    ea_sans = explicit_ea or (
        "Noto Sans SC" if resolved_profile == "windows" and _has_local_font_hint("Noto Sans SC") else "Microsoft YaHei"
    )
    if any(tok in ff for tok in ("bahnschrift", "din ", "brandnumeric", "space grotesk")):
        if resolved_profile == "windows" and _has_local_font_hint("Bahnschrift"):
            return "Bahnschrift", ea_sans, bold
        if resolved_profile == "macos":
            return "DIN Alternate", ea_sans, bold
    if resolved_profile == "windows":
        return "Segoe UI", ea_sans, bold
    if resolved_profile == "cross-platform":
        return "Arial", ea_sans, bold
    return "Helvetica Neue", ea_sans, bold


def _set_run_fonts(run: Any, latin_typeface: str, ea_typeface: str, *, font_size_px: float = 0.0) -> None:
    r_pr = run._r.get_or_add_rPr()
    # 大字号展示标题与 KPI 数字自动启用字体内置 Kerning（12pt 阈值），显著提升排版呼吸感
    if font_size_px >= 28.0:
        r_pr.set("kern", "1200")
    latin = r_pr.find(qn("a:latin"))
    if latin is None:
        latin = etree.SubElement(r_pr, qn("a:latin"))
    latin.set("typeface", latin_typeface)

    ea = r_pr.find(qn("a:ea"))
    if ea is None:
        ea = etree.SubElement(r_pr, qn("a:ea"))
    ea.set("typeface", ea_typeface)


_SCRIPTS_DIR = Path(__file__).resolve().parents[2] / "scripts"
_DISPLAY_TRACKING_FN: Any = None


def _get_display_tracking_fn() -> Any:
    global _DISPLAY_TRACKING_FN
    if _DISPLAY_TRACKING_FN is None:
        if str(_SCRIPTS_DIR) not in sys.path:
            sys.path.insert(0, str(_SCRIPTS_DIR))
        try:
            from typography import compute_display_tracking_hundredths

            _DISPLAY_TRACKING_FN = compute_display_tracking_hundredths
        except ImportError:
            _DISPLAY_TRACKING_FN = False
    return _DISPLAY_TRACKING_FN if callable(_DISPLAY_TRACKING_FN) else None


def _set_run_letter_spacing_px(run: Any, ls_px: float) -> None:
    if abs(ls_px) < 0.05:
        return
    spc = round(ls_px * PT_PER_PX * 100.0)
    run._r.get_or_add_rPr().set("spc", str(spc))


def _run_style_signature(run_data: dict[str, Any]) -> tuple[Any, ...]:
    return (
        str(run_data.get("fontFamily", "")),
        round(float(run_data.get("fontSize", 24.0)), 2),
        int(run_data.get("fontWeight", 400)),
        str(run_data.get("fontStyle", "normal")).lower(),
        str(run_data.get("color", "")),
        round(float(run_data.get("opacity", 1.0)), 3),
        round(float(run_data.get("letterSpacingPx", 0.0)), 2),
        str(run_data.get("href", "")),
    )


def _coalesce_runs(runs: list[dict[str, Any]]) -> list[dict[str, Any]]:
    merged: list[dict[str, Any]] = []
    prev_sig: tuple[Any, ...] | None = None
    for r in runs:
        txt = str(r.get("text") or "")
        if not txt:
            continue
        sig = _run_style_signature(r)
        if merged and prev_sig == sig:
            merged[-1]["text"] = str(merged[-1]["text"]) + txt
        else:
            nr = dict(r)
            nr["text"] = txt
            merged.append(nr)
            prev_sig = sig
    return merged
