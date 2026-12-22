"""verify_deck PPTX 渲染（COM/LibreOffice/Keynote）与结构审计子模块。"""
from __future__ import annotations

import hashlib
import json
import math
import os
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import Any

from PIL import Image

import measure_slide_layout as msl


def _load_sibling_module(module_stem: str) -> Any | None:
    cand_res = (Path(__file__).resolve().parent / f"{module_stem}.py").resolve()
    private_name = f"_oil_slide_{module_stem.lstrip('_')}"
    for mod_name in (private_name, module_stem):
        mod = sys.modules.get(mod_name)
        mod_file = getattr(mod, "__file__", None) if mod is not None else None
        if mod_file:
            try:
                if Path(mod_file).resolve() == cand_res:
                    return mod
            except OSError:
                pass
    if not os.path.isfile(cand_res):
        return None
    try:
        import importlib.util

        spec = importlib.util.spec_from_file_location(private_name, cand_res)
        if spec is None or spec.loader is None:
            return None
        mod = importlib.util.module_from_spec(spec)
        sys.modules[private_name] = mod
        spec.loader.exec_module(mod)
        return mod
    except Exception:
        return None

def find_soffice() -> str | None:
    for candidate in (
        shutil.which("soffice"),
        shutil.which("libreoffice"),
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        "/usr/bin/soffice",
        "/usr/bin/libreoffice",
        "C:/Program Files/LibreOffice/program/soffice.exe",
    ):
        if candidate and Path(candidate).is_file():
            return str(candidate)
    return None



def render_pptx_to_pngs(
    pptx_path: Path,
    out_dir: Path,
    *,
    include_hidden: bool = False,
    use_mupdf: bool = False,
    render_backend: str = "libreoffice",
    _find_soffice: Any = None,
    _platform: str | None = None,
) -> dict[str, Any]:
    out_dir.mkdir(parents=True, exist_ok=True)
    for old in out_dir.glob("pptx-s*.png"):
        old.unlink()

    cur_platform = sys.platform if _platform is None else _platform
    req_backend = str(render_backend or "libreoffice").strip().lower()
    if req_backend in ("auto", "powerpoint", "wps") and cur_platform == "win32":
        scripts_dir = Path(__file__).resolve().parents[2] / "scripts"
        if str(scripts_dir) not in sys.path:
            sys.path.insert(0, str(scripts_dir))
        try:
            from com_renderer import render_pptx_via_com

            com_res = render_pptx_via_com(
                pptx_path, out_dir, backend=req_backend, include_hidden=include_hidden
            )
            if com_res.get("ok"):
                return com_res
            if req_backend != "auto":
                return com_res
        except (ImportError, OSError, ValueError) as exc:
            if req_backend != "auto":
                return {"renderer": f"{req_backend}-com", "ok": False, "error": str(exc), "images": []}

    pdftoppm = shutil.which("pdftoppm")
    soffice = (_find_soffice or find_soffice)()
    if soffice:
        with tempfile.TemporaryDirectory(prefix="pptx-pdf-") as tmp:
            tmp_dir = Path(tmp)
            pdf_format = ('pdf:impress_pdf_Export:{"ExportHiddenSlides":{"type":"boolean","value":"true"}}'
                          if include_hidden else "pdf")
            profile = [f"-env:UserInstallation={(tmp_dir / 'profile').as_uri()}"]
            proc = subprocess.run(
                [soffice, *profile, "--headless", "--convert-to", pdf_format, "--outdir", str(tmp_dir), str(pptx_path)],
                capture_output=True,
                encoding="utf-8",
                errors="replace",
                timeout=90,
            )
            pdfs = list(tmp_dir.glob("*.pdf"))
            if proc.returncode == 0 and pdfs and use_mupdf:
                import pymupdf
                from PIL import Image

                saved = []
                with pymupdf.open(pdfs[0]) as document:
                    for i, page in enumerate(document, 1):
                        pw, ph = max(1.0, float(page.rect.width)), max(1.0, float(page.rect.height))
                        # 按 PDF 真实宽高比等比缩放，避免 4:3 / 3:4 / 9:16 / 1:1 被强拉变形
                        if pw >= ph:
                            scale = min(1920.0 / pw, 1080.0 / ph)
                        else:
                            scale = min(1080.0 / pw, 1920.0 / ph)
                        target_w, target_h = max(1, round(pw * scale)), max(1, round(ph * scale))
                        matrix = pymupdf.Matrix(target_w / pw, target_h / ph)
                        raster = page.get_pixmap(matrix=matrix, alpha=False, annots=False)
                        image = Image.frombytes("RGB", (raster.width, raster.height), raster.samples)
                        if image.size != (target_w, target_h):
                            image = image.resize((target_w, target_h), Image.Resampling.LANCZOS)
                        dst = out_dir / f"pptx-s{i}.png"
                        image.save(dst)
                        saved.append(str(dst))
                return {"renderer": "libreoffice+pymupdf", "ok": bool(saved), "images": saved}
            if proc.returncode == 0 and pdfs and pdftoppm:
                prefix = tmp_dir / "slide"
                p2 = subprocess.run(
                    [pdftoppm, "-png", "-r", "144", str(pdfs[0]), str(prefix)],
                    capture_output=True,
                    encoding="utf-8",
                    errors="replace",
                    timeout=90,
                )
                pages = sorted(tmp_dir.glob("slide-*.png"), key=lambda path: int(path.stem.rsplit("-", 1)[-1]))
                if p2.returncode == 0 and pages:
                    saved = []
                    for i, src in enumerate(pages, start=1):
                        dst = out_dir / f"pptx-s{i}.png"
                        shutil.copy2(src, dst)
                        saved.append(str(dst))
                    return {"renderer": "libreoffice+pdftoppm", "ok": True, "images": saved}
            return {
                "renderer": "libreoffice",
                "ok": False,
                "error": f"rc={proc.returncode} stderr={proc.stderr.strip()}",
                "images": [],
            }

    # macOS Keynote PDF export + pdftoppm fallback (avoids qlmanage PDF-in-<img> broken shapes)
    keynote_app = Path("/Applications/Keynote.app")
    if not use_mupdf and sys.platform == "darwin" and keynote_app.exists() and pdftoppm:
        import fcntl
        import time as _time

        lock_path = Path(tempfile.gettempdir()) / "oil-ppt-keynote-export.lock"
        with open(lock_path, "w") as lock_fp:
            fcntl.flock(lock_fp.fileno(), fcntl.LOCK_EX)
            try:
                # Ensure Keynote is running in the background before AppleScript touches it (avoids -600)
                subprocess.run(
                    ["open", "-g", "-a", "Keynote"],
                    capture_output=True,
                    text=True,
                    timeout=15,
                )
                with tempfile.TemporaryDirectory(prefix="pptx-keynote-") as tmp:
                    tmp_dir = Path(tmp)
                    pdf_out = tmp_dir / "deck.pdf"
                    abs_pptx = str(pptx_path.resolve())
                    script = f'''
tell application "Keynote"
    launch
    set theDoc to open POSIX file "{abs_pptx}"
    export theDoc to POSIX file "{pdf_out}" as PDF with properties {{PDF image quality:Best}}
    close theDoc saving no
end tell
'''
                    proc = None
                    for attempt in range(2):
                        try:
                            proc = subprocess.run(
                                ["osascript", "-e", script],
                                capture_output=True,
                                text=True,
                                timeout=60,
                            )
                        except subprocess.TimeoutExpired:
                            return {
                                "renderer": "keynote+pdftoppm",
                                "ok": False,
                                "error": "Keynote AppleScript export timed out (60s)",
                                "images": [],
                            }
                        if proc.returncode == 0 and pdf_out.is_file():
                            break
                        if attempt == 0 and ("-600" in (proc.stderr or "") or "not running" in (proc.stderr or "").lower()):
                            subprocess.run(["open", "-g", "-a", "Keynote"], capture_output=True, timeout=15)
                            _time.sleep(2.0)
                            continue
                        break

                    if proc and proc.returncode == 0 and pdf_out.is_file():
                        prefix = tmp_dir / "slide"
                        p2 = subprocess.run(
                            [pdftoppm, "-png", "-r", "144", str(pdf_out), str(prefix)],
                            capture_output=True,
                            text=True,
                            timeout=60,
                        )
                        pages = sorted(
                            tmp_dir.glob("slide-*.png"),
                            key=lambda path: (int(m.group(1)), path.name) if (m := re.search(r"(\d+)$", path.stem)) else (0, path.name),
                        )
                        if p2.returncode == 0 and pages:
                            saved = []
                            for i, src in enumerate(pages, start=1):
                                dst = out_dir / f"pptx-s{i}.png"
                                shutil.copy2(src, dst)
                                saved.append(str(dst))
                            return {"renderer": "keynote+pdftoppm", "ok": True, "images": saved}
                    return {
                        "renderer": "keynote+pdftoppm",
                        "ok": False,
                        "error": f"rc={proc.returncode if proc else -1} stderr={(proc.stderr if proc else '').strip()}",
                        "images": [],
                    }
            finally:
                fcntl.flock(lock_fp.fileno(), fcntl.LOCK_UN)

    return {
        "renderer": "none",
        "ok": False,
        "error": "Neither LibreOffice (soffice) nor macOS Keynote+pdftoppm is available",
        "images": [],
    }


def _rgb_hex(fill: Any) -> str | None:
    try:
        if fill.type is None:
            return None
        fc = fill.fore_color
        if fc and fc.rgb is not None:
            return f"#{str(fc.rgb).upper()}"
    except Exception:
        return None
    return None


PPTX_SIZE_WARNING_BYTES = 15 * 1024 * 1024

_CROSS_PLATFORM_SAFE_FONTS = {
    "arial",
    "arial black",
    "calibri",
    "cambria",
    "consolas",
    "courier new",
    "dejavu sans",
    "dejavu serif",
    "georgia",
    "helvetica",
    "helvetica neue",
    "hiragino sans gb",
    "liberation sans",
    "liberation serif",
    "menlo",
    "microsoft yahei",
    "noto sans",
    "noto serif",
    "pingfang sc",
    "segoe ui",
    "simhei",
    "simsun",
    "songti sc",
    "source han sans",
    "source han serif",
    "stsongti-sc-black",
    "tahoma",
    "times new roman",
    "trebuchet ms",
    "verdana",
}


def audit_pptx(
    pptx_path: Path,
    spec_path: Path | None = None,
    expected_width: int | None = None,
    expected_height: int | None = None,
) -> dict[str, Any]:
    from pptx import Presentation
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    from pptx.oxml.ns import qn

    if not pptx_path.is_file():
        return {"ok": False, "error": f"Missing PPTX file: {pptx_path}", "issues": [f"Missing {pptx_path}"], "warnings": []}

    spec: dict[str, Any] = {}
    if spec_path and spec_path.is_file():
        spec = json.loads(spec_path.read_text(encoding="utf-8"))

    pptx_bytes = pptx_path.stat().st_size
    pptx_size_mb = round(pptx_bytes / (1024.0 * 1024.0), 2)

    prs = Presentation(str(pptx_path))
    width_in = prs.slide_width.inches
    height_in = prs.slide_height.inches
    actual_ratio = width_in / max(1e-6, height_in)
    if expected_width is not None and expected_height is not None and expected_height > 0:
        target_ratios = [(float(expected_width) / float(expected_height), f"{expected_width}:{expected_height}")]
    elif isinstance(spec.get("canvas"), dict) and spec["canvas"].get("width") and spec["canvas"].get("height"):
        cw = float(spec["canvas"]["width"])
        ch = float(spec["canvas"]["height"])
        target_ratios = [(cw / ch, f"{int(cw)}:{int(ch)}")]
    else:
        target_ratios = [
            (16.0 / 9.0, "16:9"),
            (3.0 / 4.0, "3:4"),
            (9.0 / 16.0, "9:16"),
            (1.0, "1:1"),
        ]
    ratio_ok = any(abs(actual_ratio - tr) < 0.02 for tr, _ in target_ratios)

    issues: list[str] = []
    warnings: list[str] = []
    if pptx_bytes > PPTX_SIZE_WARNING_BYTES:
        warnings.append(
            f"pptx-file-size — PPTX is {pptx_size_mb:.2f} MB (> 15 MB); "
            "compress large opaque images to JPEG or inspect embedded PNG assets."
        )
    if not ratio_ok:
        expected_lbl = target_ratios[0][1] if len(target_ratios) == 1 else "16:9 / 3:4 / 9:16 / 1:1"
        issues.append(f"Slide ratio {width_in:.3f}x{height_in:.3f} in is not {expected_lbl}")

    spec_slides = spec.get("slides", []) if isinstance(spec, dict) else []
    if spec_slides and len(prs.slides) != len(spec_slides):
        issues.append(f"Expected {len(spec_slides)} slides from spec, got {len(prs.slides)}")
    elif not prs.slides:
        issues.append("PPTX contains 0 slides")

    slides_report: list[dict[str, Any]] = []
    arial_black_slides: list[int] = []
    nonstandard_fonts: set[str] = set()
    for s_idx, slide in enumerate(prs.slides, start=1):
        slide_spec = spec_slides[s_idx - 1] if s_idx <= len(spec_slides) else {}
        tier = str(slide_spec.get("tier", "")).upper()
        slide_type = str(slide_spec.get("type", "")).lower()

        text_shapes = 0
        non_empty_texts: list[str] = []
        fonts: set[str] = set()
        pictures: list[dict[str, Any]] = []
        auto_shapes = 0
        fill_counts: dict[str, int] = {}
        tile_candidates: list[tuple[float, float, str]] = []

        bg_el = slide._element.cSld.find(qn("p:bg"))
        has_picture_bg = bool(bg_el is not None and bg_el.find(".//" + qn("a:blip")) is not None)

        def _collect_tf_fonts(tf: Any) -> None:
            for para in tf.paragraphs:
                if para.font and para.font.name:
                    fonts.add(para.font.name)
                for run in para.runs:
                    if run.font and run.font.name:
                        fonts.add(run.font.name)
                    r_pr = run._r.find(qn("a:rPr"))
                    if r_pr is not None:
                        latin_el = r_pr.find(qn("a:latin"))
                        if latin_el is not None and latin_el.get("typeface"):
                            fonts.add(str(latin_el.get("typeface")))

        for shape in slide.shapes:
            if shape.has_table:
                for row in shape.table.rows:
                    for cell in row.cells:
                        ctxt = cell.text_frame.text.strip()
                        if ctxt:
                            text_shapes += 1
                            non_empty_texts.append(ctxt[:60])
                        _collect_tf_fonts(cell.text_frame)
            elif shape.has_text_frame:
                txt = shape.text_frame.text.strip()
                if txt:
                    text_shapes += 1
                    non_empty_texts.append(txt[:60])
                _collect_tf_fonts(shape.text_frame)

            if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                blob = shape.image.blob
                pictures.append(
                    {
                        "name": shape.name,
                        "size_px": list(shape.image.size),
                        "sha256_prefix": hashlib.sha256(blob).hexdigest()[:12],
                        "left_in": round(shape.left.inches, 3),
                        "top_in": round(shape.top.inches, 3),
                        "width_in": round(shape.width.inches, 3),
                        "height_in": round(shape.height.inches, 3),
                    }
                )

            if shape.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE:
                auto_shapes += 1
                hex_c = _rgb_hex(shape.fill)
                if hex_c:
                    fill_counts[hex_c] = fill_counts.get(hex_c, 0) + 1
                    # Filter out tiny indicator dots (< 0.25 in) and full-width rules when checking grid tiles
                    w_in = shape.width.inches
                    h_in = shape.height.inches
                    if 0.25 <= w_in <= 2.5 and 0.25 <= h_in <= 2.5:
                        tile_candidates.append((round(shape.top.inches, 3), round(shape.left.inches, 3), hex_c))

        for fname in fonts:
            fl = fname.strip().lower()
            if fl == "arial black":
                if s_idx not in arial_black_slides:
                    arial_black_slides.append(s_idx)
            elif fl and fl not in _CROSS_PLATFORM_SAFE_FONTS and not fl.startswith("+"):
                nonstandard_fonts.add(fname)

        if text_shapes == 0:
            issues.append(f"Slide {s_idx}: no editable non-empty text frames")

        # T1 cover plate check
        if tier == "T1" or slide_type == "cover_t1" or (
            isinstance(slide_spec.get("background"), dict) and slide_spec["background"].get("plate")
        ):
            if not has_picture_bg and not any(
                p["width_in"] >= width_in * 0.75 and p["height_in"] >= height_in * 0.73 for p in pictures
            ):
                issues.append(f"Slide {s_idx} (T1): missing full-bleed background plate image")

        # T3 proportion grid check when spec defines a grid
        grid_spec = slide_spec.get("grid") if isinstance(slide_spec, dict) else None
        if isinstance(grid_spec, dict):
            expected_total = int(grid_spec.get("totalTiles") or (grid_spec.get("cols", 0) * grid_spec.get("rows", 0)))
            lit_color = str(grid_spec.get("litColor", "#4D6BFE")).upper()
            expected_lit = grid_spec.get("litTiles", [])
            if expected_total > 0:
                if len(tile_candidates) < expected_total:
                    issues.append(f"Slide {s_idx}: expected {expected_total} native grid tiles, found {len(tile_candidates)}")
                lit_tiles = [(t, l) for (t, l, c) in tile_candidates if c == lit_color]
                if expected_lit and len(lit_tiles) != len(expected_lit):
                    issues.append(
                        f"Slide {s_idx}: expected {len(expected_lit)} {lit_color} grid tiles, found {len(lit_tiles)}"
                    )
                elif expected_lit and len(tile_candidates) == expected_total:
                    ys = sorted({t for (t, _, _) in tile_candidates})
                    xs = sorted({l for (_, l, _) in tile_candidates})
                    actual_rc = sorted([ys.index(t), xs.index(l)] for (t, l) in lit_tiles)
                    if actual_rc != sorted(expected_lit):
                        issues.append(f"Slide {s_idx}: lit tile coords {actual_rc} != spec {sorted(expected_lit)}")

        if slide_type == "bar_chart_t3":
            bars = slide_spec.get("bars") or []
            if auto_shapes < len(bars):
                issues.append(f"Slide {s_idx} (bar_chart_t3): expected >= {len(bars)} bar shapes, got {auto_shapes}")
            if text_shapes < len(bars) + 1:
                issues.append(f"Slide {s_idx} (bar_chart_t3): expected >= {len(bars) + 1} text frames")
        elif slide_type == "proportion_bar_t3":
            segs = slide_spec.get("segments") or []
            if auto_shapes < len(segs):
                issues.append(f"Slide {s_idx} (proportion_bar_t3): expected >= {len(segs)} segment shapes, got {auto_shapes}")
        elif slide_type == "spec_table_t3":
            rows = slide_spec.get("rows") or []
            cols = slide_spec.get("columns") or []
            if auto_shapes < len(rows):
                issues.append(f"Slide {s_idx} (spec_table_t3): expected >= {len(rows)} hairline/symbol shapes, got {auto_shapes}")
            if text_shapes < len(cols) + len(rows):
                issues.append(f"Slide {s_idx} (spec_table_t3): expected >= {len(cols) + len(rows)} text frames")
        elif slide_type == "step_columns_t3":
            cols = slide_spec.get("columns") or slide_spec.get("steps") or []
            if auto_shapes < len(cols) * 2:
                issues.append(f"Slide {s_idx} (step_columns_t3): expected >= {len(cols) * 2} shapes, got {auto_shapes}")

        # T3 / T4 must not cheat with a full-slide raster screenshot (except gradient backdrop on proportion_bar_t3)
        bg_spec = slide_spec.get("background") if isinstance(slide_spec.get("background"), dict) else {}
        has_grad_backdrop = slide_type == "proportion_bar_t3" and (
            bool(slide_spec.get("gradient")) or bg_spec.get("type") == "monochrome-gradient"
        )
        if tier in ("T3", "T4") and not has_grad_backdrop:
            if any(p["width_in"] > width_in * 0.75 and p["height_in"] > height_in * 0.66 for p in pictures):
                issues.append(f"Slide {s_idx} ({tier}): contains full-slide raster image instead of native shapes")

        slides_report.append(
            {
                "slide": s_idx,
                "tier": tier or None,
                "layout": slide_type or None,
                "total_shapes": len(slide.shapes),
                "editable_text_frames": text_shapes,
                "auto_shapes": auto_shapes,
                "fill_counts": fill_counts,
                "has_picture_bg": has_picture_bg,
                "pictures_count": len(pictures),
                "pictures": pictures,
                "fonts": sorted(fonts),
                "sample_texts": non_empty_texts[:6],
            }
        )

    if arial_black_slides:
        sl_lbl = ", ".join(f"s{n}" for n in arial_black_slides)
        warnings.append(
            f"pptx-heavy-font-widening — Slide(s) {sl_lbl} use 'Arial Black' (mapped from font-weight >= 800), "
            "which renders wider than web sans fonts in Keynote/PowerPoint; verify headline wraps or use weight 700."
        )
    if nonstandard_fonts:
        f_lbl = ", ".join(sorted(nonstandard_fonts)[:6])
        warnings.append(
            f"pptx-nonstandard-font — Font(s) [{f_lbl}] may fall back on systems without local installation; "
            "verify Keynote/PowerPoint line wraps."
        )

    try:
        _h2p = _load_sibling_module("html_to_pptx")
        if _h2p is None or not hasattr(_h2p, "audit_pptx_timing_xml"):
            issues.append(
                "pptx-timing-audit-unavailable — sibling html_to_pptx.audit_pptx_timing_xml could not be loaded."
            )
        else:
            issues.extend(_h2p.audit_pptx_timing_xml(pptx_path))
    except Exception as exc:
        issues.append(f"pptx-timing-audit-error — failed to audit OOXML <p:timing>: {exc}")

    return {
        "ok": len(issues) == 0,
        "pptx_path": str(pptx_path),
        "pptx_bytes": pptx_bytes,
        "pptx_size_mb": pptx_size_mb,
        "dimensions_in": [round(width_in, 4), round(height_in, 4)],
        "slide_count": len(prs.slides),
        "issues": issues,
        "warnings": warnings,
        "slides": slides_report,
    }


def check_html_pptx_image_parity(
    html_rep: dict[str, Any] | None,
    pptx_audit: dict[str, Any] | None,
) -> list[str]:
    """Fail if any PPTX slide drops a visible HTML <img> element during export."""
    if not isinstance(html_rep, dict) or not isinstance(pptx_audit, dict):
        return []
    pptx_by_slide = {
        int(s["slide"]): s
        for s in (pptx_audit.get("slides") or [])
        if isinstance(s, dict) and isinstance(s.get("slide"), int)
    }
    parity_issues: list[str] = []
    for h_slide in (html_rep.get("slides") or []):
        if not isinstance(h_slide, dict) or not isinstance(h_slide.get("slide"), int):
            continue
        s_idx = int(h_slide["slide"])
        p_slide = pptx_by_slide.get(s_idx)
        if p_slide is None:
            continue
        metrics = h_slide.get("metrics") or {}
        if "allVisibleImgCount" in metrics:
            html_img_count = int(metrics.get("allVisibleImgCount") or 0)
            full_bleed_count = int(metrics.get("fullBleedImgCount") or 0)
        else:
            vis_imgs = metrics.get("visibleImages") or []
            html_img_count = len(vis_imgs)
            cw = int(html_rep.get("width") or 1920)
            ch = int(html_rep.get("height") or 1080)
            full_bleed_count = sum(
                1
                for im in vis_imgs
                if int(im.get("x") or 0) <= 2
                and int(im.get("y") or 0) <= 2
                and int(im.get("w") or 0) >= cw - 4
                and int(im.get("h") or 0) >= ch - 4
            )
        has_pic_bg = bool(p_slide.get("has_picture_bg"))
        pptx_pic_count = int(
            p_slide["pictures_count"]
            if "pictures_count" in p_slide
            else len(p_slide.get("pictures") or [])
        )
        promoted_bg_imgs = min(1, full_bleed_count) if has_pic_bg else 0
        expected_min_pics = max(0, html_img_count - promoted_bg_imgs)
        if pptx_pic_count < expected_min_pics:
            parity_issues.append(
                f"Slide {s_idx}: pptx-missing-image — HTML renders {html_img_count} visible <img> element(s) "
                f"(expected >= {expected_min_pics} native PPTX <p:pic> shape(s)), "
                f"but PPTX slide contains only {pptx_pic_count}."
            )
    return parity_issues


