"""幻灯片原生 OOXML 转场（<p:transition>）与入场/点击步进时序（<p:timing>）发射器（由 html_to_pptx 拆出）。"""
from __future__ import annotations

from typing import Any

from pptx.oxml import parse_xml
from pptx.oxml.ns import qn

_NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
_NS_P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"
_NS_P159 = "http://schemas.microsoft.com/office/powerpoint/2015/09/main"
_NS_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"

_MOTION_DEFAULTS: dict[str, dict[str, int]] = {
    "none": {"fade": 0, "push": 0, "push-up": 0, "wipe": 0, "zoom": 0, "prism": 0, "blinds": 0, "blinds-vert": 0, "blinds-horz": 0, "morph": 0, "morph-char": 0, "morph-word": 0, "enter": 0, "stagger": 0},
    "refined": {"fade": 480, "push": 420, "push-up": 420, "wipe": 420, "zoom": 480, "prism": 680, "blinds": 860, "blinds-vert": 860, "blinds-horz": 860, "morph": 900, "morph-char": 980, "morph-word": 940, "enter": 320, "stagger": 50},
    "cinematic": {"fade": 640, "push": 480, "push-up": 480, "wipe": 480, "zoom": 560, "prism": 760, "blinds": 900, "blinds-vert": 900, "blinds-horz": 900, "morph": 1020, "morph-char": 1120, "morph-word": 1060, "enter": 380, "stagger": 60},
}


def _insert_slide_motion_node(slide: Any, node: Any, slot: str) -> None:
    """Insert <p:transition>/<mc:AlternateContent> or <p:timing> in strict ECMA-376 <p:sld> order."""
    sld = slide._element
    tag_c_sld = f"{{{_NS_P}}}cSld"
    tag_clr_map = f"{{{_NS_P}}}clrMapOvr"
    tag_trans = f"{{{_NS_P}}}transition"
    tag_timing = f"{{{_NS_P}}}timing"
    tag_ext = f"{{{_NS_P}}}extLst"
    tag_mc_ac = f"{{{_NS_MC}}}AlternateContent"

    if slot == "transition":
        for ch in list(sld):
            if ch.tag == tag_trans:
                sld.remove(ch)
            elif ch.tag == tag_mc_ac and ch.find(f".//{{{_NS_P}}}transition") is not None:
                sld.remove(ch)
        insert_idx = 0
        for idx, ch in enumerate(list(sld)):
            if ch.tag in (tag_c_sld, tag_clr_map):
                insert_idx = idx + 1
        sld.insert(insert_idx, node)
    elif slot == "timing":
        for ch in list(sld):
            if ch.tag == tag_timing:
                sld.remove(ch)
        ext_el = sld.find(tag_ext)
        if ext_el is not None:
            sld.insert(list(sld).index(ext_el), node)
        else:
            sld.append(node)


def _apply_slide_transition(slide: Any, transition_kind: str, dur_ms: int, *, native_morph: bool = False) -> str:
    """Inject native OOXML <p:transition> (morph / prism / push / push-up / wipe / zoom / fade)."""
    kind = (transition_kind or "none").strip().lower()
    if kind == "none" or dur_ms <= 0:
        return "none"
    dur = int(dur_ms) if native_morph else max(150, min(2500, int(dur_ms)))
    spd = "slow" if native_morph or dur > 1050 else ("fast" if dur <= 500 else "med")

    if kind in ("crossfade", "optical-fade"):
        xml = (
            f'<mc:AlternateContent xmlns:mc="{_NS_MC}" xmlns:p="{_NS_P}" '
            f'xmlns:p14="{_NS_P14}">'
            f'<mc:Choice xmlns:p159="{_NS_P159}" Requires="p159">'
            f'<p:transition spd="{spd}" p14:dur="{dur}">'
            f'<p159:morph option="byObject"/>'
            f"</p:transition>"
            f"</mc:Choice>"
            f"<mc:Fallback>"
            f'<p:transition spd="{spd}" p14:dur="{dur}"><p:fade thruBlk="0"/></p:transition>'
            f"</mc:Fallback>"
            f"</mc:AlternateContent>"
        )
        _insert_slide_motion_node(slide, parse_xml(xml), "transition")
        c_sld = slide._element.find(f"{{{_NS_P}}}cSld")
        if c_sld is not None:
            c_sld.set("name", "yf-crossfade")
        return "fade"

    if kind in ("morph", "morph-char", "morph-word"):
        opt_map = {"morph": "byObject", "morph-char": "byChar", "morph-word": "byWord"}
        morph_opt = opt_map[kind]
        fade_ms = min(dur, 950, max(540, round(dur * .78)))
        fade_spd = "slow" if native_morph else ("med" if fade_ms >= 500 else "fast")
        fallback = f'spd="{fade_spd}" p14:dur="{fade_ms}"'
        xml = (
            f'<mc:AlternateContent xmlns:mc="{_NS_MC}" xmlns:p="{_NS_P}" '
            f'xmlns:p14="{_NS_P14}">'
            f'<mc:Choice xmlns:p159="{_NS_P159}" Requires="p159">'
            f'<p:transition spd="{spd}" p14:dur="{dur}">'
            f'<p159:morph option="{morph_opt}"/>'
            f"</p:transition>"
            f"</mc:Choice>"
            f"<mc:Fallback>"
            f'<p:transition {fallback}><p:fade thruBlk="0"/></p:transition>'
            f"</mc:Fallback>"
            f"</mc:AlternateContent>"
        )
        _insert_slide_motion_node(slide, parse_xml(xml), "transition")
        return kind

    if kind == "prism":
        xml = (
            f'<mc:AlternateContent xmlns:mc="{_NS_MC}" xmlns:p="{_NS_P}" xmlns:p14="{_NS_P14}">'
            f'<mc:Choice Requires="p14">'
            f'<p:transition spd="{spd}" p14:dur="{dur}">'
            f'<p14:prism dir="l" isContent="1"/>'
            f"</p:transition>"
            f"</mc:Choice>"
            f"<mc:Fallback>"
            f'<p:transition spd="med" p14:dur="420"><p:push dir="l"/></p:transition>'
            f"</mc:Fallback>"
            f"</mc:AlternateContent>"
        )
        _insert_slide_motion_node(slide, parse_xml(xml), "transition")
        return "prism"

    if kind in ("push", "push-up"):
        direction = "u" if kind == "push-up" else "r"
        xml = (
            f'<p:transition xmlns:p="{_NS_P}" xmlns:p14="{_NS_P14}" '
            f'spd="{spd}" p14:dur="{dur}"><p:push dir="{direction}"/></p:transition>'
        )
        _insert_slide_motion_node(slide, parse_xml(xml), "transition")
        return kind

    if kind == "wipe":
        xml = (
            f'<p:transition xmlns:p="{_NS_P}" xmlns:p14="{_NS_P14}" '
            f'spd="{spd}" p14:dur="{dur}"><p:wipe dir="l"/></p:transition>'
        )
        _insert_slide_motion_node(slide, parse_xml(xml), "transition")
        return "wipe"

    if kind in ("blinds", "blinds-vert", "blinds-horz"):
        direction = "horz" if kind == "blinds-horz" else "vert"
        xml = (
            f'<p:transition xmlns:p="{_NS_P}" xmlns:p14="{_NS_P14}" '
            f'spd="{spd}" p14:dur="{dur}"><p:blinds dir="{direction}"/></p:transition>'
        )
        _insert_slide_motion_node(slide, parse_xml(xml), "transition")
        return "blinds"

    if kind == "zoom":
        xml = (
            f'<p:transition xmlns:p="{_NS_P}" xmlns:p14="{_NS_P14}" '
            f'spd="{spd}" p14:dur="{dur}"><p:zoom dir="in"/></p:transition>'
        )
        _insert_slide_motion_node(slide, parse_xml(xml), "transition")
        return "zoom"

    xml = (
        f'<p:transition xmlns:p="{_NS_P}" xmlns:p14="{_NS_P14}" '
        f'spd="{spd}" p14:dur="{dur}"><p:fade thruBlk="0"/></p:transition>'
    )
    _insert_slide_motion_node(slide, parse_xml(xml), "transition")
    return "fade"


def _build_entrance_effect_xml(
    spid: int,
    anim_kind: str,
    node_type: str,
    delay_ms: int,
    dur_ms: int,
    next_id: Any,
    *,
    native_morph: bool = False,
    anim_offset: float | None = None,
) -> str:
    """Build a valid OOXML <p:par> entrance node for a single shape spid."""
    kind = (anim_kind or "float-up").strip().lower()
    dur = max(120, min(2400, int(dur_ms)))
    delay = max(0, int(delay_ms))

    preset_map = {
        "fade": ("10", "0"),
        "cinema-fade": ("10", "0"),
        "float-up": ("42", "0"),
        "float-left": ("42", "0"),
        "wipe": ("22", "8"),
        "wipe-right": ("22", "8"),
        "wipe-up": ("22", "4"),
        "blinds-h": ("3", "10"),
        "blinds-v": ("3", "5"),
        "barn-h": ("16", "10"),
        "barn-v": ("16", "5"),
        "scale-in": ("23", "16"),
    }
    preset_id, preset_sub = preset_map.get(kind, ("42", "0"))

    id_outer = next_id()
    id_set = next_id()
    id_fx = next_id()

    set_xml = (
        f"<p:set>"
        f'<p:cBhvr><p:cTn id="{id_set}" dur="1" fill="hold">'
        f'<p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>'
        f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>'
        f"<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>"
        f"</p:cBhvr>"
        f'<p:to><p:strVal val="visible"/></p:to>'
        f"</p:set>"
    )

    if kind in ("wipe", "wipe-right", "wipe-up", "blinds-h", "blinds-v", "barn-h", "barn-v"):
        filter_map = {
            "wipe": "wipe(left)",
            "wipe-right": "wipe(right)",
            "wipe-up": "wipe(up)",
            "blinds-h": "blinds(horizontal)",
            "blinds-v": "blinds(vertical)",
            "barn-h": "barn(outVertical)",
            "barn-v": "barn(outHorizontal)",
        }
        fx_xml = (
            f'<p:animEffect transition="in" filter="{filter_map[kind]}">'
            f'<p:cBhvr><p:cTn id="{id_fx}" dur="{dur}"/>'
            f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr>'
            f"</p:animEffect>"
        )
        extra_xml = ""
    else:
        fx_xml = (
            f'<p:animEffect transition="in" filter="fade">'
            f'<p:cBhvr><p:cTn id="{id_fx}" dur="{dur}"/>'
            f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr>'
            f"</p:animEffect>"
        )
        extra_xml = ""
        if kind == "float-up":
            default_off = 0.03 if native_morph else 0.024
            offset = f"{anim_offset:.4f}".rstrip("0").rstrip(".") if anim_offset is not None else str(default_off)
            decel = "100000" if (native_morph or anim_offset is not None) else "80000"
            if native_morph:
                extra_xml = (
                    f'<p:anim calcmode="lin" valueType="num">'
                    f'<p:cBhvr><p:cTn id="{next_id()}" dur="{dur}" fill="hold"/>'
                    f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>'
                    f'<p:attrNameLst><p:attrName>ppt_x</p:attrName></p:attrNameLst></p:cBhvr>'
                    f'<p:tavLst><p:tav tm="0"><p:val><p:strVal val="#ppt_x"/></p:val></p:tav>'
                    f'<p:tav tm="100000"><p:val><p:strVal val="#ppt_x"/></p:val></p:tav></p:tavLst></p:anim>'
                )
            id_move = next_id()
            extra_xml += (
                f'<p:anim calcmode="lin" valueType="num">'
                f'<p:cBhvr><p:cTn id="{id_move}" dur="{dur}" decel="{decel}" fill="hold"/>'
                f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>'
                f"<p:attrNameLst><p:attrName>ppt_y</p:attrName></p:attrNameLst>"
                f"</p:cBhvr>"
                f"<p:tavLst>"
                f'<p:tav tm="0"><p:val><p:strVal val="#ppt_y+{offset}"/></p:val></p:tav>'
                f'<p:tav tm="100000"><p:val><p:strVal val="#ppt_y"/></p:val></p:tav>'
                f"</p:tavLst>"
                f"</p:anim>"
            )
        elif kind == "float-left":
            offset = f"{anim_offset:.4f}".rstrip("0").rstrip(".") if anim_offset is not None else "0.020"
            id_move = next_id()
            extra_xml = (
                f'<p:anim calcmode="lin" valueType="num">'
                f'<p:cBhvr><p:cTn id="{id_move}" dur="{dur}" decel="85000" fill="hold"/>'
                f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>'
                f"<p:attrNameLst><p:attrName>ppt_x</p:attrName></p:attrNameLst>"
                f"</p:cBhvr>"
                f"<p:tavLst>"
                f'<p:tav tm="0"><p:val><p:strVal val="#ppt_x+{offset}"/></p:val></p:tav>'
                f'<p:tav tm="100000"><p:val><p:strVal val="#ppt_x"/></p:val></p:tav>'
                f"</p:tavLst>"
                f"</p:anim>"
            )
        elif kind == "scale-in":
            id_scale = next_id()
            extra_xml = (
                f"<p:animScale>"
                f'<p:cBhvr><p:cTn id="{id_scale}" dur="{dur}" decel="85000" fill="hold"/>'
                f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>'
                f"</p:cBhvr>"
                f'<p:from x="95000" y="95000"/><p:to x="100000" y="100000"/>'
                f"</p:animScale>"
            )

    return (
        f"<p:par>"
        f'<p:cTn id="{id_outer}" presetID="{preset_id}" presetClass="entr" presetSubtype="{preset_sub}" '
        f'fill="hold" grpId="0" nodeType="{node_type}">'
        f'<p:stCondLst><p:cond delay="{delay}"/></p:stCondLst>'
        f"<p:childTnLst>{set_xml}{fx_xml}{extra_xml}</p:childTnLst>"
        f"</p:cTn>"
        f"</p:par>"
    )


def _apply_slide_timing(
    slide: Any, anim_entries: list[dict[str, Any]], preset_cfg: dict[str, int], *,
    native_morph: bool = False, fade_out_spid: int | None = None,
) -> int:
    """Inject native OOXML <p:timing> for auto-staggered and optional click-step entrance builds."""
    if preset_cfg.get("enter", 0) <= 0:
        return 0

    dedup: list[dict[str, Any]] = []
    seen_spids: set[int] = set()
    for ent in anim_entries:
        spid = int(ent["spid"])
        if spid in seen_spids:
            continue
        seen_spids.add(spid)
        dedup.append(ent)
    if not dedup and fade_out_spid is None:
        return 0

    auto_items = [e for e in dedup if e.get("trigger") != "click"]
    click_items = [e for e in dedup if e.get("trigger") == "click"]

    id_box = [2]  # id=1 tmRoot, id=2 mainSeq

    def _next_id() -> int:
        id_box[0] += 1
        return id_box[0]

    seq_groups_xml: list[str] = []
    default_dur = preset_cfg["enter"]
    stagger_ms = preset_cfg["stagger"]

    if auto_items or fade_out_spid is not None:
        auto_sorted = sorted(auto_items, key=lambda e: (int(e.get("order") or 1), int(e.get("seq") or 0)))
        id_grp_outer = _next_id()
        id_grp_inner = _next_id()
        children_xml: list[str] = []
        for idx, ent in enumerate(auto_sorted):
            ord_num = max(1, int(ent.get("order") or 1))
            delay_val = ent.get("delay_ms")
            delay = int(delay_val) if delay_val is not None else (ord_num - 1) * stagger_ms
            dur_val = ent.get("dur_ms")
            dur = int(dur_val) if dur_val is not None else default_dur
            children_xml.append(
                _build_entrance_effect_xml(
                    spid=int(ent["spid"]),
                    anim_kind=str(ent.get("anim") or "float-up"),
                    node_type="withEffect",
                    delay_ms=delay,
                    dur_ms=dur,
                    next_id=_next_id,
                    native_morph=native_morph,
                    anim_offset=ent.get("offset"),
                )
            )
        if fade_out_spid is not None:
            children_xml.append(
                f'<p:par><p:cTn id="{_next_id()}" presetID="10" presetClass="exit" '
                f'presetSubtype="0" fill="hold" grpId="0" nodeType="withEffect">'
                f'<p:stCondLst><p:cond delay="600"/></p:stCondLst><p:childTnLst>'
                f'<p:animEffect transition="out" filter="fade"><p:cBhvr>'
                f'<p:cTn id="{_next_id()}" dur="600" fill="hold"/>'
                f'<p:tgtEl><p:spTgt spid="{fade_out_spid}"/></p:tgtEl>'
                f'</p:cBhvr></p:animEffect></p:childTnLst></p:cTn></p:par>'
            )
        seq_groups_xml.append(
            f"<p:par>"
            f'<p:cTn id="{id_grp_outer}" fill="hold">'
            f'<p:stCondLst><p:cond delay="indefinite"/><p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond></p:stCondLst>'
            f"<p:childTnLst><p:par>"
            f'<p:cTn id="{id_grp_inner}" fill="hold">'
            f'<p:stCondLst><p:cond delay="0"/></p:stCondLst>'
            f"<p:childTnLst>{''.join(children_xml)}</p:childTnLst>"
            f"</p:cTn></p:par></p:childTnLst>"
            f"</p:cTn></p:par>"
        )

    if click_items:
        by_order: dict[int, list[dict[str, Any]]] = {}
        for idx, ent in enumerate(click_items):
            ord_key = int(ent.get("order") or (idx + 1))
            by_order.setdefault(ord_key, []).append(ent)
        for ord_key in sorted(by_order.keys()):
            grp = by_order[ord_key]
            id_grp_outer = _next_id()
            id_grp_inner = _next_id()
            children_xml = []
            for idx, ent in enumerate(grp):
                nt = "clickEffect" if idx == 0 else "withEffect"
                delay_val = ent.get("delay_ms")
                delay = int(delay_val) if delay_val is not None else min(idx * 25, 180)
                dur_val = ent.get("dur_ms")
                dur = int(dur_val) if dur_val is not None else default_dur
                children_xml.append(
                    _build_entrance_effect_xml(
                        spid=int(ent["spid"]),
                        anim_kind=str(ent.get("anim") or "float-up"),
                        node_type=nt,
                        delay_ms=delay,
                        dur_ms=dur,
                        next_id=_next_id,
                        native_morph=native_morph,
                        anim_offset=ent.get("offset"),
                    )
                )
            seq_groups_xml.append(
                f"<p:par>"
                f'<p:cTn id="{id_grp_outer}" fill="hold">'
                f'<p:stCondLst><p:cond delay="indefinite"/></p:stCondLst>'
                f"<p:childTnLst><p:par>"
                f'<p:cTn id="{id_grp_inner}" fill="hold">'
                f'<p:stCondLst><p:cond delay="0"/></p:stCondLst>'
                f"<p:childTnLst>{''.join(children_xml)}</p:childTnLst>"
                f"</p:cTn></p:par></p:childTnLst>"
                f"</p:cTn></p:par>"
            )

    # Per MS-OI29500, <p:bldP spid="..."/> may ONLY target text-bearing <p:sp> shapes (never <p:pic>)
    text_sp_ids: set[int] = set()
    sp_tree = slide._element.find(f".//{{{_NS_P}}}cSld/{{{_NS_P}}}spTree")
    if sp_tree is not None:
        for sp_el in sp_tree.findall(f".//{{{_NS_P}}}sp"):
            text_body = sp_el.find(f"{{{_NS_P}}}txBody")
            if text_body is None or (native_morph and not any(
                (text.text or "").strip() for text in text_body.iter(qn("a:t"))
            )):
                continue
            c_nv_pr = sp_el.find(f"{{{_NS_P}}}nvSpPr/{{{_NS_P}}}cNvPr")
            if c_nv_pr is not None and (c_nv_pr.get("id") or "").isdigit():
                text_sp_ids.add(int(c_nv_pr.get("id")))

    bld_spids = [int(e["spid"]) for e in dedup if int(e["spid"]) in text_sp_ids]
    anim_bg = ' animBg="1"' if native_morph else ""
    bld_lst_xml = (
        f"<p:bldLst>{''.join(f'<p:bldP spid=\"{sid}\" grpId=\"0\"{anim_bg}/>' for sid in bld_spids)}</p:bldLst>"
        if bld_spids
        else ""
    )
    timing_xml = (
        f'<p:timing xmlns:p="{_NS_P}">'
        f"<p:tnLst><p:par>"
        f'<p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot">'
        f"<p:childTnLst>"
        f'<p:seq concurrent="1" nextAc="seek">'
        f'<p:cTn id="2" dur="indefinite" nodeType="mainSeq">'
        f"<p:childTnLst>{''.join(seq_groups_xml)}</p:childTnLst>"
        f"</p:cTn>"
        f'<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>'
        f'<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst>'
        f"</p:seq>"
        f"</p:childTnLst>"
        f"</p:cTn>"
        f"</p:par></p:tnLst>"
        f"{bld_lst_xml}"
        f"</p:timing>"
    )
    _insert_slide_motion_node(slide, parse_xml(timing_xml), "timing")
    return len(dedup)
