"""幻灯片 Manifest 校验、资产解析与已编译 PPTX 时序/结构审计（由 html_to_pptx 拆出）。"""
from __future__ import annotations

import base64
import hashlib
import math
import re
import tempfile
import urllib.parse
from pathlib import Path
from typing import Any

from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.oxml.ns import qn

from _media_emit import CANVAS_H_PX, CANVAS_W_PX, EMU_PER_PX
from _slide_motion_emit import _NS_P, _NS_P159

SLIDE_W_EMU = round(CANVAS_W_PX * EMU_PER_PX)
SLIDE_H_EMU = round(CANVAS_H_PX * EMU_PER_PX)

MANIFEST_VERSION = 1
_VALID_MANIFEST_ITEM_KINDS = frozenset(
    {"box", "table", "transformed_visual", "gradient_box", "svg", "img", "text"}
)


def _is_within_root(candidate: Path, root: Path) -> bool:
    try:
        candidate.resolve().relative_to(root.resolve())
        return True
    except ValueError:
        return False


def _resolve_local_img_path(
    src: str,
    serve_root: Path,
    port: int,
    allowed_root: Path | None = None,
) -> Path | None:
    if not src or src.startswith("data:") or src.startswith("blob:") or "\0" in src:
        return None
    serve_abs = serve_root.resolve()
    boundary = allowed_root.resolve() if allowed_root is not None else serve_abs
    parsed = urllib.parse.urlparse(src)
    if parsed.scheme in ("http", "https"):
        # Static HTTP URLs resolve ONLY for the local render server's exact host and bound port.
        if parsed.scheme != "http" or parsed.hostname != "127.0.0.1" or parsed.port != port:
            return None
        rel = urllib.parse.unquote(parsed.path).lstrip("/")
    elif not parsed.scheme:
        if src.startswith("//"):
            return None
        rel = urllib.parse.unquote(parsed.path).lstrip("/")
    else:
        return None

    if not rel or "\0" in rel:
        return None
    parts = [p for p in rel.replace("\\", "/").split("/") if p]
    if not parts or any(p in (".", "..") for p in parts):
        return None

    cand = (serve_abs / Path(*parts)).resolve()
    if not _is_within_root(cand, serve_abs) or not _is_within_root(cand, boundary):
        return None
    if cand.is_file():
        return cand
    return None


def _image_has_transparency(img_path: Path) -> bool:
    try:
        with Image.open(img_path) as im:
            if im.mode in ("RGBA", "LA") or "transparency" in im.info:
                alpha = im.convert("RGBA").getchannel("A")
                lo, _ = alpha.getextrema()
                return lo < 252
            return False
    except Exception:
        return True


def _extract_single_bg_url(bg_image_css: str | None) -> str | None:
    """Return URL string if CSS background-image is a single url(...) without gradients/multiple layers."""
    if not bg_image_css:
        return None
    m = re.match(r"""^\s*url\(\s*(['"]?)([^'")]+)\1\s*\)\s*$""", bg_image_css.strip(), re.IGNORECASE)
    return m.group(2).strip() if m else None


def audit_pptx_timing_xml(pptx_path: Path) -> list[str]:
    """Audit slide OOXML <p:timing> trees for PowerPoint entrance-animation defects."""
    if not Path(pptx_path).is_file():
        return [f"Missing PPTX file: {pptx_path}"]
    prs = Presentation(str(pptx_path))
    issues: list[str] = []
    for idx, slide in enumerate(prs.slides, start=1):
        sld_el = slide._element

        # Collect slide shapes (spid -> local tag) and text-bearing <p:sp> IDs
        all_shape_tags: dict[int, str] = {}
        text_sp_ids: set[int] = set()
        sp_tree = sld_el.find(f".//{{{_NS_P}}}cSld/{{{_NS_P}}}spTree")
        if sp_tree is not None:
            for el in sp_tree.iter():
                tag = el.tag
                if not isinstance(tag, str) or not tag.startswith(f"{{{_NS_P}}}"):
                    continue
                local = tag.split("}", 1)[1]
                nv_tag = {
                    "sp": "nvSpPr",
                    "pic": "nvPicPr",
                    "graphicFrame": "nvGraphicFramePr",
                    "cxnSp": "nvCxnSpPr",
                    "grpSp": "nvGrpSpPr",
                }.get(local)
                if not nv_tag:
                    continue
                c_nv_pr = el.find(f"{{{_NS_P}}}{nv_tag}/{{{_NS_P}}}cNvPr")
                if c_nv_pr is None:
                    continue
                sid_raw = (c_nv_pr.get("id") or "").strip()
                if not sid_raw.isdigit():
                    continue
                sid = int(sid_raw)
                all_shape_tags[sid] = local
                if local == "sp" and el.find(f"{{{_NS_P}}}txBody") is not None:
                    text_sp_ids.add(sid)

        # 1. Every <p:set> targeting style.visibility must have <p:to><p:strVal val="visible|hidden"/>
        for set_el in sld_el.findall(f".//{{{_NS_P}}}set"):
            attrs = [
                (a.text or "").strip()
                for a in set_el.findall(f".//{{{_NS_P}}}attrName")
                if (a.text or "").strip()
            ]
            if "style.visibility" in attrs:
                str_vals = set_el.findall(f"{{{_NS_P}}}to/{{{_NS_P}}}strVal")
                if not str_vals:
                    issues.append(
                        f"Slide {idx}: <p:set> targeting style.visibility is missing <p:to><p:strVal>"
                    )
                else:
                    for sv in str_vals:
                        val = (sv.get("val") or "").strip()
                        if val not in ("visible", "hidden"):
                            issues.append(
                                f"Slide {idx}: invalid <p:set> style.visibility value {val!r} (must be 'visible' or 'hidden')"
                            )

        # 2. Validate cTn/@id references and direct <p:par> triggers under mainSeq
        for timing_el in sld_el.findall(f".//{{{_NS_P}}}timing"):
            valid_ctn_ids = {
                c.get("id")
                for c in timing_el.findall(f".//{{{_NS_P}}}cTn")
                if c.get("id")
            }
            for tn_el in timing_el.findall(f".//{{{_NS_P}}}tn"):
                ref_id = (tn_el.get("val") or "").strip()
                if not ref_id or ref_id not in valid_ctn_ids:
                    issues.append(
                        f"Slide {idx}: <p:timing> <p:tn val={ref_id!r}/> references nonexistent cTn id"
                    )

            for ctn in timing_el.findall(f".//{{{_NS_P}}}cTn[@nodeType='mainSeq']"):
                child_lst = ctn.find(f"{{{_NS_P}}}childTnLst")
                if child_lst is None:
                    continue
                for par in child_lst.findall(f"{{{_NS_P}}}par"):
                    par_ctn = par.find(f"{{{_NS_P}}}cTn")
                    if par_ctn is None:
                        continue
                    st_lst = par_ctn.find(f"{{{_NS_P}}}stCondLst")
                    conds = st_lst.findall(f"{{{_NS_P}}}cond") if st_lst is not None else []
                    if conds and all(
                        c.get("delay") == "0" and not c.get("evt") and len(c) == 0
                        for c in conds
                    ):
                        issues.append(
                            f'Slide {idx}: mainSeq child <p:par> has bare <p:cond delay="0"/> without delay="indefinite" or event trigger'
                        )
                    has_indef = any(c.get("delay") == "indefinite" for c in conds)
                    if has_indef:
                        desc_node_types = {
                            (c.get("nodeType") or "").strip()
                            for c in par.findall(f".//{{{_NS_P}}}cTn")
                        }
                        has_click = "clickEffect" in desc_node_types
                        has_non_click = bool(desc_node_types & {"withEffect", "afterEffect"})
                        if has_non_click and not has_click:
                            has_evt_tn = any(
                                bool((c.get("evt") or "").strip())
                                and any(
                                    (t.get("val") or "").strip() in valid_ctn_ids
                                    for t in c.findall(f"{{{_NS_P}}}tn")
                                )
                                for c in conds
                            )
                            if not has_evt_tn:
                                issues.append(
                                    f'Slide {idx}: mainSeq auto-entrance <p:par> has delay="indefinite" without a valid sibling event <p:cond evt="..."><p:tn val="..."/></p:cond>'
                                )

        # 3. Zero <p:anim> nodes using #ppt_x or #ppt_y with additive="sum" (which doubles coordinates)
        for anim_el in sld_el.findall(f".//{{{_NS_P}}}anim"):
            cbhvr = anim_el.find(f"{{{_NS_P}}}cBhvr")
            if cbhvr is None or (cbhvr.get("additive") or "").strip().lower() != "sum":
                continue
            str_vals = [(sv.get("val") or "") for sv in anim_el.findall(f".//{{{_NS_P}}}strVal")]
            if any("#ppt_x" in v or "#ppt_y" in v for v in str_vals):
                issues.append(
                    f'Slide {idx}: <p:anim> with #ppt_x/#ppt_y formula must not use additive="sum"'
                )

        # 4. Every <p:bldP spid="..."/> must target an existing text-bearing <p:sp> (never <p:pic>)
        for bld_el in sld_el.findall(f".//{{{_NS_P}}}bldLst/{{{_NS_P}}}bldP"):
            sid_raw = (bld_el.get("spid") or "").strip()
            if not sid_raw.isdigit():
                issues.append(f"Slide {idx}: <p:bldP> has invalid spid {sid_raw!r}")
                continue
            sid = int(sid_raw)
            if sid not in all_shape_tags:
                issues.append(f"Slide {idx}: <p:bldP spid=\"{sid}\"/> references nonexistent shape")
            elif sid not in text_sp_ids:
                issues.append(
                    f"Slide {idx}: <p:bldP spid=\"{sid}\"/> targets non-text-bearing <p:{all_shape_tags[sid]}> instead of text-bearing <p:sp>"
                )

    return issues


def audit_compiled_pptx(
    pptx_path: Path,
    expected_slides: int | None = None,
    expected_w_emu: int | None = None,
    expected_h_emu: int | None = None,
) -> dict[str, Any]:
    if not pptx_path.is_file():
        return {"ok": False, "issues": [f"Missing PPTX file: {pptx_path}"]}
    prs = Presentation(str(pptx_path))
    issues: list[str] = []

    if expected_w_emu is not None and expected_h_emu is not None:
        if prs.slide_width != expected_w_emu or prs.slide_height != expected_h_emu:
            issues.append(
                f"Unexpected EMU dimensions: {prs.slide_width}x{prs.slide_height} (expected {expected_w_emu}x{expected_h_emu})"
            )
    else:
        valid_emus = {
            (round(w * EMU_PER_PX), round(h * EMU_PER_PX))
            for w, h in ((1920, 1080), (1080, 1440), (1080, 1920), (1440, 1440), (int(CANVAS_W_PX), int(CANVAS_H_PX)))
        } | {(int(SLIDE_W_EMU), int(SLIDE_H_EMU))}
        if (int(prs.slide_width), int(prs.slide_height)) not in valid_emus:
            issues.append(
                f"Unexpected EMU dimensions: {prs.slide_width}x{prs.slide_height} (expected {SLIDE_W_EMU}x{SLIDE_H_EMU})"
            )
    if expected_slides is not None and len(prs.slides) != expected_slides:
        issues.append(f"Slide count mismatch: expected {expected_slides}, got {len(prs.slides)}")
    if not prs.slides:
        issues.append("PPTX has 0 slides")

    slides_info: list[dict[str, Any]] = []
    for idx, slide in enumerate(prs.slides, start=1):
        shapes_count = len(slide.shapes)
        text_boxes_count = 0
        pictures_count = 0
        auto_shapes_count = 0
        tables_count = 0
        table_text_cells = 0
        fonts: set[str] = set()
        samples: list[str] = []

        for shape in slide.shapes:
            if shape.has_table:
                tables_count += 1
                for row in shape.table.rows:
                    for cell in row.cells:
                        ctxt = cell.text_frame.text.strip()
                        if ctxt:
                            table_text_cells += 1
                            if len(samples) < 6:
                                samples.append(ctxt.replace("\n", " / ")[:60])
                        for para in cell.text_frame.paragraphs:
                            for run in para.runs:
                                if run.font and run.font.name:
                                    fonts.add(run.font.name)
            elif shape.has_text_frame:
                txt = shape.text_frame.text.strip()
                if txt:
                    text_boxes_count += 1
                    if len(samples) < 6:
                        samples.append(txt.replace("\n", " / ")[:60])
                for para in shape.text_frame.paragraphs:
                    for run in para.runs:
                        if run.font and run.font.name:
                            fonts.add(run.font.name)
                        r_pr = run._r.find(qn("a:rPr"))
                        if r_pr is not None:
                            ea_el = r_pr.find(qn("a:ea"))
                            if ea_el is not None and ea_el.get("typeface"):
                                fonts.add(str(ea_el.get("typeface")))
            if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                pictures_count += 1
            elif shape.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE:
                auto_shapes_count += 1

        if (text_boxes_count + table_text_cells) < 1:
            issues.append(f"Slide {idx}: only {text_boxes_count} editable text boxes and {table_text_cells} table cells (expected >= 1)")

        sld_el = slide._element
        morph_el = sld_el.find(f".//{{{_NS_P159}}}morph")
        trans_el = sld_el.find(f".//{{{_NS_P}}}transition")
        if morph_el is not None:
            slide_trans_name = "morph"
        elif trans_el is not None:
            if trans_el.find(f"{{{_NS_P}}}push") is not None:
                slide_trans_name = "push"
            elif trans_el.find(f"{{{_NS_P}}}fade") is not None:
                slide_trans_name = "fade"
            else:
                slide_trans_name = "other"
        else:
            slide_trans_name = "none"
        morph_shapes_count = sum(1 for sh in slide.shapes if str(getattr(sh, "name", "") or "").startswith("!!"))
        animated_spids = {
            el.get("spid")
            for el in sld_el.findall(f".//{{{_NS_P}}}timing//{{{_NS_P}}}spTgt")
            if el.get("spid")
        }

        slides_info.append(
            {
                "slide": idx,
                "shapes_count": shapes_count,
                "text_boxes_count": text_boxes_count,
                "auto_shapes_count": auto_shapes_count,
                "pictures_count": pictures_count,
                "tables_count": tables_count,
                "transition": slide_trans_name,
                "has_morph": morph_el is not None,
                "morph_shapes_count": morph_shapes_count,
                "animated_shapes_count": len(animated_spids),
                "fonts": sorted(fonts),
                "sample_texts": samples,
            }
        )

    issues.extend(audit_pptx_timing_xml(pptx_path))

    return {
        "ok": len(issues) == 0,
        "pptx_path": str(pptx_path),
        "emu_dimensions": [int(prs.slide_width), int(prs.slide_height)],
        "dimensions_in": [round(prs.slide_width.inches, 4), round(prs.slide_height.inches, 4)],
        "slide_count": len(prs.slides),
        "issues": issues,
        "slides": slides_info,
    }


def _is_finite_num(val: Any) -> bool:
    if isinstance(val, bool) or not isinstance(val, (int, float)):
        return False
    try:
        return math.isfinite(float(val))
    except (TypeError, ValueError, OverflowError):
        return False


def extract_slide_capture_requests(
    slide_data: dict[str, Any],
    canvas_w: float = CANVAS_W_PX,
    canvas_h: float = CANVAS_H_PX,
) -> list[dict[str, Any]]:
    explicit = slide_data.get("captureRequests")
    if isinstance(explicit, list):
        return [r for r in explicit if isinstance(r, dict) and r.get("captureId")]

    slide_idx = int(slide_data.get("slideIdx") or 1)
    requests_out: list[dict[str, Any]] = []
    if slide_data.get("hasBackgroundImage") and not _extract_single_bg_url(slide_data.get("backgroundImageCss")):
        requests_out.append(
            {
                "captureId": f"s{slide_idx}-bg",
                "kind": "slide_bg",
                "slideIdx": slide_idx,
                "hideChildren": True,
            }
        )

    fg_count = 0
    has_bg_pic = bool(slide_data.get("hasBackgroundImage"))
    for item in slide_data.get("items") or []:
        if not isinstance(item, dict):
            continue
        kind = item.get("kind")
        cid = item.get("captureId")
        if kind == "transformed_visual" and cid:
            req_entry: dict[str, Any] = {
                "captureId": str(cid),
                "kind": "transformed_visual",
                "slideIdx": slide_idx,
                "rect": item.get("rect"),
                "hideChildren": bool(item.get("hideChildren")),
            }
            if item.get("captureClip"):
                req_entry["captureClip"] = True
            requests_out.append(req_entry)
            fg_count += 1
        elif kind == "gradient_box" and cid:
            requests_out.append(
                {
                    "captureId": str(cid),
                    "kind": "gradient_box",
                    "slideIdx": slide_idx,
                    "rect": item.get("rect"),
                    "hideChildren": bool(item.get("hasChildren")),
                }
            )
            fg_count += 1
        elif kind == "svg" and cid:
            requests_out.append(
                {
                    "captureId": str(cid),
                    "kind": "svg",
                    "slideIdx": slide_idx,
                    "rect": item.get("rect"),
                    "hideChildren": False,
                }
            )
            fg_count += 1
        elif kind == "img":
            r = item.get("rect") or {}
            x = float(r.get("x", 0.0))
            y = float(r.get("y", 0.0))
            w = float(r.get("w", 0.0))
            h = float(r.get("h", 0.0))
            is_full_bleed_bottom = (
                fg_count == 0
                and x <= 2.0
                and y <= 2.0
                and w >= canvas_w - 4.0
                and h >= canvas_h - 4.0
                and not (item.get("motion") or {}).get("morphId")
            )
            if is_full_bleed_bottom:
                img_opacity = float(item.get("opacity", 1.0))
                if (item.get("needsCapture") or img_opacity < 0.99 or has_bg_pic) and cid:
                    requests_out.append(
                        {
                            "captureId": str(cid),
                            "kind": "slide_bg_with_bottom_img" if has_bg_pic else "img",
                            "slideIdx": slide_idx,
                            "rect": r,
                            "hideChildren": False,
                        }
                    )
                has_bg_pic = True
            else:
                if item.get("needsCapture") and cid:
                    requests_out.append(
                        {
                            "captureId": str(cid),
                            "kind": "img",
                            "slideIdx": slide_idx,
                            "rect": r,
                            "hideChildren": False,
                        }
                    )
                fg_count += 1
        else:
            fg_count += 1
    return requests_out


def validate_slide_manifest(
    manifest: Any,
    *,
    check_sanity: bool = False,
) -> dict[str, Any]:
    if not isinstance(manifest, dict):
        raise ValueError("Slide manifest must be a JSON object")

    ver = manifest.get("manifest_version")
    if isinstance(ver, bool) or not isinstance(ver, int) or ver != MANIFEST_VERSION:
        raise ValueError(
            f"Unsupported or missing manifest_version: {ver!r} (expected {MANIFEST_VERSION})"
        )

    canvas = manifest.get("canvas")
    if not isinstance(canvas, dict):
        raise ValueError("Manifest 'canvas' must be an object with 'width' and 'height'")
    raw_w = canvas.get("width")
    raw_h = canvas.get("height")
    if not _is_finite_num(raw_w) or not _is_finite_num(raw_h):
        raise ValueError("Manifest canvas width and height must be finite numbers")
    canvas_w = int(round(float(raw_w)))
    canvas_h = int(round(float(raw_h)))
    if canvas_w < 64 or canvas_w > 10000 or canvas_h < 64 or canvas_h > 10000:
        raise ValueError(f"Manifest canvas dimensions out of valid range: {canvas_w}x{canvas_h}")

    slides = manifest.get("slides")
    if not isinstance(slides, list) or len(slides) == 0:
        raise ValueError("Manifest 'slides' must be a non-empty list")
    if len(slides) > 200:
        raise ValueError(f"Manifest 'slides' exceeds maximum slide count (200): {len(slides)}")

    for idx, slide in enumerate(slides, start=1):
        if not isinstance(slide, dict):
            raise ValueError(f"Slide #{idx} in manifest must be an object")
        items = slide.get("items")
        if not isinstance(items, list):
            raise ValueError(f"Slide #{idx} 'items' must be a list")
        cap_reqs = slide.get("captureRequests")
        if cap_reqs is not None and not isinstance(cap_reqs, list):
            raise ValueError(f"Slide #{idx} 'captureRequests' must be a list when present")

        text_item_count = 0
        for item_idx, item in enumerate(items):
            if not isinstance(item, dict):
                raise ValueError(f"Slide #{idx} item #{item_idx} must be an object")
            kind = item.get("kind")
            if not isinstance(kind, str) or kind not in _VALID_MANIFEST_ITEM_KINDS:
                raise ValueError(f"Slide #{idx} item #{item_idx} has invalid kind: {kind!r}")

            if kind == "text":
                if "blockWidth" in item and item["blockWidth"] is not None:
                    bw = item["blockWidth"]
                    if not _is_finite_num(bw) or float(bw) <= 0:
                        raise ValueError(
                            f"Slide #{idx} text item #{item_idx} has invalid 'blockWidth': {bw!r} (expected finite number > 0)"
                        )
                if "direction" in item and item["direction"] is not None:
                    direction = item["direction"]
                    if not isinstance(direction, str) or direction not in ("ltr", "rtl"):
                        raise ValueError(
                            f"Slide #{idx} text item #{item_idx} has invalid 'direction': {direction!r} (expected 'ltr' or 'rtl')"
                        )
                lines = item.get("lines")
                if not isinstance(lines, list) or len(lines) == 0:
                    raise ValueError(f"Slide #{idx} text item #{item_idx} must have non-empty 'lines'")
                for ln in lines:
                    if not isinstance(ln, dict):
                        raise ValueError(f"Slide #{idx} text line must be an object")
                    if "joinFromPrev" in ln and ln["joinFromPrev"] is not None:
                        jfp = ln["joinFromPrev"]
                        if not isinstance(jfp, str) or jfp not in ("hard", "space", "direct"):
                            raise ValueError(
                                f"Slide #{idx} text line has invalid 'joinFromPrev': {jfp!r} (expected 'hard', 'space', or 'direct')"
                            )
                    for coord in ("x", "y", "w", "h"):
                        if not _is_finite_num(ln.get(coord)):
                            raise ValueError(f"Slide #{idx} text line missing finite '{coord}'")
                    lx, ly, lw, lh = float(ln["x"]), float(ln["y"]), float(ln["w"]), float(ln["h"])
                    if lw <= 0 or lh <= 0:
                        raise ValueError(f"Slide #{idx} text line has non-positive size: {lw}x{lh}")
                    if check_sanity and (
                        lx + lw <= 0
                        or lx >= canvas_w
                        or ly + lh <= 0
                        or ly >= canvas_h
                        or lx < -canvas_w * 0.5
                        or ly < -canvas_h * 0.5
                        or lx + lw > canvas_w * 1.5
                        or ly + lh > canvas_h * 1.5
                    ):
                        raise ValueError(
                            f"Sanity check failed on slide #{idx}: text line box ({lx},{ly},{lw},{lh}) outside canvas {canvas_w}x{canvas_h}"
                        )
                    runs = ln.get("runs")
                    if not isinstance(runs, list) or len(runs) == 0:
                        raise ValueError(f"Slide #{idx} text line must have non-empty 'runs'")
                    for r_i, r in enumerate(runs):
                        if not isinstance(r, dict):
                            raise ValueError(f"Slide #{idx} text line run #{r_i} must be an object")
                        if "href" in r and r["href"] is not None and not isinstance(r["href"], str):
                            raise ValueError(f"Slide #{idx} text line run #{r_i} 'href' must be a string")
                    if any(str(r.get("text") or "").strip() for r in runs):
                        text_item_count += 1
            else:
                if kind == "img" and "cropMask" in item and item["cropMask"] is not None and not isinstance(item["cropMask"], str):
                    raise ValueError(f"Slide #{idx} img item #{item_idx} 'cropMask' must be a string")
                if kind == "table":
                    text_item_count += 1
                rect = item.get("rect")
                if not isinstance(rect, dict):
                    raise ValueError(f"Slide #{idx} {kind} item #{item_idx} must have a 'rect' object")
                for coord in ("x", "y", "w", "h"):
                    if not _is_finite_num(rect.get(coord)):
                        raise ValueError(f"Slide #{idx} {kind} item #{item_idx} rect missing finite '{coord}'")
                rx, ry, rw, rh = float(rect["x"]), float(rect["y"]), float(rect["w"]), float(rect["h"])
                if rw <= 0 or rh <= 0:
                    raise ValueError(f"Slide #{idx} {kind} item #{item_idx} has non-positive size: {rw}x{rh}")
                if check_sanity and (
                    rx + rw <= 0
                    or rx >= canvas_w
                    or ry + rh <= 0
                    or ry >= canvas_h
                    or rx < -canvas_w * 0.5
                    or ry < -canvas_h * 0.5
                    or rx + rw > canvas_w * 1.5
                    or ry + rh > canvas_h * 1.5
                ):
                    raise ValueError(
                        f"Sanity check failed on slide #{idx}: {kind} box ({rx},{ry},{rw},{rh}) outside canvas {canvas_w}x{canvas_h}"
                    )

        if check_sanity and slide.get("hasVisibleText") is True and text_item_count == 0:
            raise ValueError(
                f"Sanity check failed on slide #{idx}: slide has visible text in DOM but zero text items in manifest"
            )

    return manifest


def _normalize_asset_key_variants(raw_ref: str) -> list[str]:
    ref = str(raw_ref or "").strip()
    if not ref or ref.startswith("data:") or ref.startswith("blob:") or "\0" in ref:
        return []
    candidates: list[str] = [ref]
    parsed = urllib.parse.urlparse(ref)
    path_part = urllib.parse.unquote(parsed.path or "").replace("\\", "/").strip()
    if path_part:
        clean_path = path_part.lstrip("/")
        if clean_path and clean_path not in candidates:
            candidates.append(clean_path)
        m_api = re.match(r"^api/runs/[^/]+/assets/(.+)$", clean_path)
        if m_api:
            api_rel = m_api.group(1).lstrip("/")
            if api_rel and api_rel not in candidates:
                candidates.append(api_rel)

    expanded: list[str] = []
    for cand in candidates:
        if cand not in expanded:
            expanded.append(cand)
        no_up = re.sub(r"^(?:\.\./|\./)+", "", cand).lstrip("/")
        if no_up and no_up not in expanded:
            expanded.append(no_up)
        if no_up.startswith("web/"):
            without_web = no_up[4:]
            if without_web and without_web not in expanded:
                expanded.append(without_web)
        elif no_up.startswith("assets/"):
            with_web = f"web/{no_up}"
            if with_web not in expanded:
                expanded.append(with_web)
    return expanded


class _ManifestAssetResolver:
    """Resolves manifest asset references by URL, local path, data URI, or in-memory bytes."""

    def __init__(
        self,
        assets: Any,
        tmp_dir: Path,
        *,
        serve_root: Path | None = None,
        port: int | None = None,
        allowed_root: Path | None = None,
    ) -> None:
        self.tmp_dir = tmp_dir
        self.serve_root = serve_root.resolve() if serve_root is not None else None
        self.port = port
        self.allowed_root = allowed_root.resolve() if allowed_root is not None else None
        self.asset_dirs: list[Path] = []
        self.entries: dict[str, Any] = {}
        self._materialized: dict[str, Path] = {}

        if isinstance(assets, (str, Path)):
            p = Path(assets).resolve()
            if p.is_dir():
                self.asset_dirs.append(p)
        elif isinstance(assets, dict):
            for k, v in assets.items():
                self._register_entry(str(k), v)
        elif isinstance(assets, list):
            for item in assets:
                if not isinstance(item, dict):
                    continue
                key = str(
                    item.get("rel_path")
                    or item.get("captureId")
                    or item.get("name")
                    or item.get("src")
                    or ""
                ).strip()
                if key:
                    self._register_entry(key, item)

        for d in (self.serve_root, self.allowed_root):
            if d is not None and d not in self.asset_dirs and d.is_dir():
                self.asset_dirs.append(d)

    def _register_entry(self, key: str, value: Any) -> None:
        self.entries[key] = value
        for variant in _normalize_asset_key_variants(key):
            self.entries.setdefault(variant, value)
        if not key.lower().endswith(".png"):
            self.entries.setdefault(f"{key}.png", value)

    def _materialize_value(self, key_hint: str, val: Any) -> Path | None:
        if isinstance(val, Path):
            p = val.resolve()
            if self.allowed_root is not None and not _is_within_root(p, self.allowed_root) and not _is_within_root(p, self.tmp_dir.resolve()):
                return None
            return p if p.is_file() else None

        raw_bytes: bytes | None = None
        if isinstance(val, (bytes, bytearray, memoryview)):
            raw_bytes = bytes(val)
        elif isinstance(val, dict):
            if isinstance(val.get("bytes"), (bytes, bytearray, memoryview)):
                raw_bytes = bytes(val["bytes"])
            elif isinstance(val.get("path"), (str, Path)):
                return self._materialize_value(key_hint, Path(val["path"]))
            else:
                b64 = val.get("base64") or val.get("data_base64")
                if isinstance(b64, str) and b64.strip():
                    if b64.startswith("data:"):
                        return self._decode_data_uri(b64)
                    try:
                        raw_bytes = base64.b64decode(b64)
                    except Exception:
                        return None
        elif isinstance(val, str):
            s = val.strip()
            if not s:
                return None
            if s.startswith("data:"):
                return self._decode_data_uri(s)
            if "\0" not in s and len(s) < 1024:
                cand_p = Path(s)
                if cand_p.is_absolute():
                    resolved = cand_p.resolve()
                    if (self.allowed_root is None or _is_within_root(resolved, self.allowed_root) or _is_within_root(resolved, self.tmp_dir.resolve())) and resolved.is_file():
                        return resolved
                else:
                    for root in self.asset_dirs:
                        boundary = self.allowed_root or root
                        resolved = (root / cand_p).resolve()
                        if _is_within_root(resolved, root) and _is_within_root(resolved, boundary) and resolved.is_file():
                            return resolved
            try:
                raw_bytes = base64.b64decode(s, validate=True)
            except Exception:
                return None

        if not raw_bytes:
            return None
        digest = hashlib.sha256(raw_bytes).hexdigest()[:16]
        ext = Path(key_hint.split("?")[0]).suffix.lower()
        if ext not in (".png", ".jpg", ".jpeg", ".webp", ".gif"):
            ext = ".png"
        out_p = self.tmp_dir / f"asset-{digest}{ext}"
        if not out_p.is_file():
            out_p.write_bytes(raw_bytes)
        return out_p

    def _decode_data_uri(self, uri: str) -> Path | None:
        m = re.match(r"^data:([^;,]+)?(?:;charset=[^;,]+)?(;base64)?,(.*)$", uri, re.DOTALL | re.IGNORECASE)
        if not m:
            return None
        mime = (m.group(1) or "image/png").strip().lower()
        is_b64 = bool(m.group(2))
        payload = m.group(3) or ""
        try:
            raw = base64.b64decode(payload) if is_b64 else urllib.parse.unquote_to_bytes(payload)
        except Exception:
            return None
        if not raw:
            return None
        ext = ".png"
        if "jpeg" in mime or "jpg" in mime:
            ext = ".jpg"
        elif "webp" in mime:
            ext = ".webp"
        elif "gif" in mime:
            ext = ".gif"
        digest = hashlib.sha256(raw).hexdigest()[:16]
        out_p = self.tmp_dir / f"data-{digest}{ext}"
        if not out_p.is_file():
            out_p.write_bytes(raw)
        return out_p

    def resolve_capture(self, capture_id: str) -> Path | None:
        if not capture_id:
            return None
        for cand in (capture_id, f"{capture_id}.png"):
            if cand in self._materialized:
                return self._materialized[cand]
            if cand in self.entries:
                p = self._materialize_value(cand, self.entries[cand])
                if p is not None:
                    self._materialized[cand] = p
                    return p
            for root in self.asset_dirs:
                boundary = self.allowed_root or root
                p = (root / cand).resolve()
                if _is_within_root(p, root) and _is_within_root(p, boundary) and p.is_file():
                    self._materialized[cand] = p
                    return p
        return None

    def resolve(self, src: str | None) -> Path | None:
        if not src or not isinstance(src, str):
            return None
        s = src.strip()
        if not s or "\0" in s or s.startswith("blob:"):
            return None
        if s in self._materialized:
            return self._materialized[s]
        if s.startswith("data:"):
            p = self._decode_data_uri(s)
            if p is not None:
                self._materialized[s] = p
            return p

        variants = _normalize_asset_key_variants(s)
        for v in variants:
            if v in self.entries:
                p = self._materialize_value(v, self.entries[v])
                if p is not None:
                    self._materialized[s] = p
                    return p

        if self.serve_root is not None and self.port is not None:
            p = _resolve_local_img_path(s, self.serve_root, self.port, allowed_root=self.allowed_root)
            if p is not None:
                self._materialized[s] = p
                return p

        parsed = urllib.parse.urlparse(s)
        if parsed.scheme in ("http", "https"):
            if self.port is not None:
                return None
            if parsed.hostname not in ("127.0.0.1", "localhost"):
                return None
        elif parsed.scheme:
            return None
        elif s.startswith("//"):
            return None

        for root in self.asset_dirs:
            boundary = self.allowed_root or root
            for v in variants:
                if "://" in v or v.startswith("/"):
                    continue
                parts = [pt for pt in v.replace("\\", "/").split("/") if pt]
                if not parts or any(pt in (".", "..") for pt in parts):
                    continue
                cand_p = (root / Path(*parts)).resolve()
                if _is_within_root(cand_p, root) and _is_within_root(cand_p, boundary) and cand_p.is_file():
                    self._materialized[s] = cand_p
                    return cand_p
        return None


def get_unfulfilled_capture_requests(
    manifest: dict[str, Any],
    assets: Any = None,
    *,
    allowed_root: Path | None = None,
) -> list[dict[str, Any]]:
    validate_slide_manifest(manifest)
    canvas = manifest["canvas"]
    canvas_w = float(canvas["width"])
    canvas_h = float(canvas["height"])
    unfulfilled: list[dict[str, Any]] = []

    with tempfile.TemporaryDirectory(prefix="h2p-cap-check-") as tmp_str:
        resolver = _ManifestAssetResolver(assets, Path(tmp_str), allowed_root=allowed_root)
        for slide_data in manifest.get("slides") or []:
            s_idx = int(slide_data.get("slideIdx") or 1)
            has_picture_bg = False
            if slide_data.get("hasBackgroundImage"):
                single_url = _extract_single_bg_url(slide_data.get("backgroundImageCss"))
                local_bg_p = resolver.resolve(single_url) if single_url else None
                if local_bg_p is not None:
                    has_picture_bg = True
                elif resolver.resolve_capture(f"s{s_idx}-bg") is not None:
                    has_picture_bg = True
                else:
                    unfulfilled.append(
                        {
                            "captureId": f"s{s_idx}-bg",
                            "kind": "slide_bg",
                            "slideIdx": s_idx,
                        }
                    )

            fg_emitted = 0
            for item in slide_data.get("items") or []:
                kind = item.get("kind")
                cid = str(item.get("captureId") or "").strip()
                if kind in ("transformed_visual", "gradient_box", "svg"):
                    if not cid or resolver.resolve_capture(cid) is None:
                        unfulfilled.append(
                            {
                                "captureId": cid or f"s{s_idx}-{kind}",
                                "kind": kind,
                                "slideIdx": s_idx,
                            }
                        )
                    fg_emitted += 1
                elif kind == "img":
                    r = item.get("rect") or {}
                    x, y, w, h = float(r.get("x", 0)), float(r.get("y", 0)), float(r.get("w", 0)), float(r.get("h", 0))
                    is_full_bleed_bottom = (
                        fg_emitted == 0
                        and x <= 2.0
                        and y <= 2.0
                        and w >= canvas_w - 4.0
                        and h >= canvas_h - 4.0
                        and not (item.get("motion") or {}).get("morphId")
                    )
                    if is_full_bleed_bottom:
                        img_opacity = float(item.get("opacity", 1.0))
                        local_p = resolver.resolve(item.get("src", "")) if not item.get("needsCapture") else None
                        can_direct_bg = (
                            local_p is not None
                            and img_opacity >= 0.99
                            and (not has_picture_bg or not _image_has_transparency(local_p))
                        )
                        if can_direct_bg:
                            has_picture_bg = True
                            continue
                        if not cid or (
                            resolver.resolve_capture(f"{cid}-bg") is None
                            and resolver.resolve_capture(cid) is None
                        ):
                            unfulfilled.append(
                                {
                                    "captureId": cid or f"s{s_idx}-fullbleed-img",
                                    "kind": "slide_bg_with_bottom_img" if has_picture_bg else "img",
                                    "slideIdx": s_idx,
                                }
                            )
                        has_picture_bg = True
                        continue

                    if not item.get("needsCapture"):
                        local_p = resolver.resolve(item.get("src", ""))
                        if local_p is not None:
                            fg_emitted += 1
                            continue
                    if not cid or resolver.resolve_capture(cid) is None:
                        unfulfilled.append(
                            {
                                "captureId": cid or f"s{s_idx}-img",
                                "kind": "img",
                                "slideIdx": s_idx,
                            }
                        )
                    fg_emitted += 1
                elif kind == "table":
                    if int(item.get("nRows") or 0) >= 2 and int(item.get("nCols") or 0) >= 2:
                        fg_emitted += 1
                else:
                    fg_emitted += 1
    return unfulfilled
