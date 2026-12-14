"""跨页翻页库。每组动作由两页的可编辑图形或文字构成，无位图依赖。"""
from __future__ import annotations

import math
import re
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE as Shape
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.util import Pt
from .ooxml import _set_solid_alpha, _set_run_font, add_open_orbit_ring, place_z, set_outer_shadow

# 名称、建议时长和稳定参照。每个名称对应一套几何变化。
TURNS = {
    "gate": ("银幕开幅", 1320, "保留中缝，上下露出舞台"),
    "scroll": ("双轴展卷", 1440, "两端卷轴外移，露出横幅"),
    "fold": ("书脊翻叶", 1380, "页角沿书脊翻至另一侧"),
    "diagonal": ("斜面交接", 1180, "两片斜面在不同边角退让"),
    "diamond": ("菱窗归正", 1240, "同心方窗错角转正"),
    "orbit": ("分环拨转", 1320, "分段圆环围绕同一中心转动"),
    "ripple": ("月晕扩散", 1380, "圆心不动，外圈分层扩散"),
    "leaf": ("折扇舒展", 1420, "扇骨围绕同一支点依次打开"),
    "path": ("路线接力", 1160, "沿折线移动进度与站点"),
    "focus": ("局部圈读", 1080, "移动观察框，背景与旁注保持原位"),
    "panels": ("分栏让位", 1240, "相邻栏目轮换宽窄"),
    "bars": ("错落生长", 1140, "保持共同基线，竖片长短交替"),
    "scan": ("光带掠过", 1120, "斜光束扫过原位标题"),
    "brush": ("笔锋横写", 1190, "多股浓淡笔触以不同长度收放"),
    "comb": ("梳齿推进", 1250, "阶梯竖片逐段放开同一画面"),
    "type": ("题字疏合", 1180, "短标题从疏排到合拢，字序不变"),
}
SCENES = {
    "opening": ("gate", "diamond", "diagonal"),
    "chapter": ("orbit", "fold", "panels"),
    "culture": ("scroll", "leaf", "ripple", "brush"),
    "detail": ("focus", "ripple", "scan"),
    "comparison": ("panels", "focus", "diagonal"),
    "process": ("path", "bars", "comb"),
    "closing": ("brush", "fold", "ripple"),
}


def choose_turn(scene, recent=()):
    """按内容关系选取，优先避开最近两次动作。"""
    if scene not in SCENES:
        raise ValueError(f"未知翻页场景 {scene}，可用 {', '.join(SCENES)}")
    return next(k for k in SCENES[scene] if k not in recent[-2:])


def add_turn(deck, index, spec, canvas=(1920, 1080), recent=()):
    """在目标页及上一可见页建立配对。index 从 0 开始。已有原生时长优先。"""
    from html_to_pptx import _apply_slide_transition

    if not 0 < index < len(deck.slides) or deck.slides[index]._element.get("show") in ("0", "false"):
        raise ValueError("翻页须放在有可见前页的目标页上。")
    prev = next((i for i in range(index-1, -1, -1)
                 if deck.slides[i]._element.get("show") not in ("0", "false")), None)
    if prev is None:
        raise ValueError("找不到可见前页。")
    kind = spec.get("style") or choose_turn(spec.get("scene"), recent)
    if kind not in TURNS:
        raise ValueError(f"未知翻页 {kind}，可用 {', '.join(TURNS)}")
    cw, ch = canvas
    box = spec.get("box", [0, 0, cw, ch])
    if not isinstance(box, (list, tuple)) or len(box) != 4 or not all(
            type(v) in (int, float) and math.isfinite(v) for v in box):
        raise ValueError("翻页位置应为四个有限数字。")
    x, y, w, h = box
    if min(x, y) < 0 or w < 80 or h < 80 or x+w > cw or y+h > ch:
        raise ValueError(f"翻页区域越界或太小：{box}")
    colors = [str(spec.get(k, default)).lstrip("#") for k, default in
              (("ink", "1B4341"), ("accent", "A9462D"), ("paper", "F6F0DF"))]
    if not all(re.fullmatch("[0-9a-fA-F]{6}", c) for c in colors):
        raise ValueError("颜色需为六位十六进制。")
    word = spec.get("text", "")
    if kind == "type" and (not isinstance(word, str) or not 2 <= len(word) <= 10 or
                           any(c.isspace() or not c.isprintable() for c in word) or
                           min(h*.63, w/(len(word)*1.7)) < 28):
        raise ValueError("题字需要 2 至 10 个可见字符和足够的排字空间。")
    z = spec.get("z", "behind")
    reverse = spec.get("reverse", False)
    ms = spec.get("dur_ms", TURNS[kind][1])
    if z not in ("front", "behind") or type(reverse) is not bool or type(ms) is not int or not 150 <= ms <= 2500:
        raise ValueError("z 仅限 front 或 behind，reverse 用布尔值，时长为 150 至 2500 毫秒。")
    pair = deck.slides[prev], deck.slides[index]
    prefix = f"!!turn-{index+1}-"
    if any(o.name.startswith(prefix) for sl in pair for o in sl.shapes):
        raise ValueError("每次翻页只指定一套主动作。")
    target = pair[1]._element
    if target.xpath("./p:transition") and not target.xpath(".//*[local-name()='morph']"):
        raise ValueError("page_turn 与原切换冲突，请将目标页显式设置为 morph。")
    count = 0
    for state, slide in enumerate(pair):
        count += _state(slide, kind, state ^ reverse, box, colors, word,
                        spec.get("font", "KaiTi"), z, prefix+kind+"-",
                        deck.slide_width/cw, deck.slide_height/ch)
    if "dur_ms" in spec or not target.xpath(".//*[local-name()='morph']"):
        _apply_slide_transition(pair[1], "morph", ms)
    return kind, count


def _state(slide, kind, end, box, colors, word, font, z, prefix, sx, sy):
    x, y, w, h = box
    ink, accent, paper = colors
    cursor = [-1]
    objects = []
    unit = min(w, h)

    def finish(o, color, opacity=1, rot=0, outline=0):
        o.name = prefix + str(len(objects))
        o.rotation = rot % 360
        set_outer_shadow(o, None)
        if outline:
            o.fill.background()
            o.line.color.rgb = RGBColor.from_string(color)
            o.line.width = max(1, round(outline * min(sx, sy)))
        else:
            if color:
                _set_solid_alpha(o, color, opacity)
            else:
                o.fill.background()
            o.line.fill.background()
        place_z(slide, o, z, behind_cursor=cursor)
        objects.append(o)
        return o

    def shape(a, b, c, d, color, opacity=1, rot=0, outline=0, form=Shape.RECTANGLE):
        o = slide.shapes.add_shape(form, round((x+a*w)*sx), round((y+b*h)*sy),
                                   max(1, round(c*w*sx)), max(1, round(d*h*sy)))
        return finish(o, color, opacity, rot, outline)

    def circ(cx, cy, diameter, color, opacity=1, outline=0):
        u, v = diameter*unit/w, diameter*unit/h
        return shape(cx-u/2, cy-v/2, u, v, color, opacity, 0, outline, Shape.OVAL)

    def poly(points, color, opacity=1):
        pts = [(round((x+a*w)*sx), round((y+b*h)*sy)) for a, b in points]
        fb = slide.shapes.build_freeform(*pts[0])
        fb.add_line_segments(pts[1:], close=True)
        return finish(fb.convert_to_shape(), color, opacity)

    if kind == "gate":
        for side in (0, 1):
            edge = .16 if end else .25
            for n, tone in enumerate((ink, accent, paper)):
                m = edge * (1 - n*.09)
                shape(0, 1-m if side else 0, 1, m, tone, (1, .9, 1)[n])
    elif kind == "scroll":
        gap = .09 if end else .145
        for side in (0, 1):
            a = (1-gap) if side else gap
            shape(a if side else 0, .060, gap, .88, paper)
            for j, tone in enumerate((ink, accent, paper)):
                shape(a + (-.016, -.009, -.003)[j], (.012, .06, .074)[j],
                      (.032, .018, .006)[j], (.976, .88, .852)[j], tone)
            for cy in (.027, .973):
                circ(a, cy, .048, accent)
    elif kind == "fold":
        # 固定书脊，双页内沿不动，折角向另一页让位。
        for i in (0, 1):
            a = .5 if i else .03
            shape(a, .12, .47, .79, ink, .22)
            shape(a, .10, .47, .79, paper)
            shape(a+.026, .15, .418, .69, accent, outline=2)
        a = .26 if end else .74
        poly([(.5,.10),(a,.015),(a,.78),(.5,.89)], ink, .91)
        poly([(.5,.10),(a,.015),(.5,.27)], accent, .88)
        shape(.497, .087, .006, .82, accent)
    elif kind == "diagonal":
        for i in (0, 1):
            edge = .12 if (i == end) else .32
            for off, tone in ((0, accent), (.034, ink)):
                a = edge-off
                pts = [(0,0),(a+.145,0),(a,1),(0,1)]
                poly([(1-u,1-v) for u,v in pts] if i else pts, tone)
    elif kind == "diamond":
        for j in range(3):
            a = (.63-j*.10) * unit/w
            b = (.63-j*.10) * unit/h
            shape(.5-a/2,.5-b/2,a,b, (ink,accent,ink)[j],
                  rot=(2*j if end else 45-7*j), outline=(4,7,2)[j])
    elif kind == "orbit":
        for j, (d, sweep) in enumerate(((.96,255),(.81,135),(.72,218))):
            arc = add_open_orbit_ring(slide, (x+w*.5)*sx/6350, (y+h*.5)*sy/6350,
                                      unit*d*min(sx,sy)/6350, start_deg=j*107, sweep_deg=sweep,
                                      thickness=(.012,.036,.015)[j], rot_deg=(85,-100,48)[j]*end,
                                      color_hex=(ink,accent,ink)[j], name=prefix+str(j),
                                      z=z, behind_cursor=cursor)
            objects.append(arc)
        a = math.radians(85*end)
        circ(.5+.445*unit/w*math.cos(a),.5+.445*unit/h*math.sin(a),.07,accent)
    elif kind == "ripple":
        for i, d in enumerate((.96,.84,.67)):
            circ(.5,.5,d if end else d*(.74-.045*i), (ink,accent,ink)[i], outline=(1.8,4,2)[i])
    elif kind == "leaf":
        # 各片从纸扇同一支点张开，避免围绕自身中心平移。
        for i in range(-4,5):
            a = math.radians(i*(13 if end else 5))
            r = .69*unit
            pts = [(.5,.88)] + [(.5+math.sin(t)*r/w,.88-math.cos(t)*r/h) for t in (a-.109,a+.109)]
            poly(pts, ink if i%2 else accent, .94 if i%2 else .78)
        circ(.5,.865,.052,paper)
    elif kind == "path":
        loc = [(.10,.72),(.355,.46),(.625,.59),(.9,.26)]
        for i, ((a,b),(c,d)) in enumerate(zip(loc,loc[1:])):
            poly([(a,b-.006),(c,d-.006),(c,d+.006),(a,b+.006)],accent if i<1+end else ink,.82)
        for i,(a,b) in enumerate(loc):
            circ(a,b,.078,accent if i<=1+end else ink)
        a,b=loc[1+end]
        circ(a,b,.225,accent,outline=4)
    elif kind == "focus":
        a,b = ((.36,.185) if end else (.16,.24))
        u,v = ((.45,.62) if end else (.39,.53))
        shape(a,b,u,v,accent,outline=2.5)
        for i in (0,1):
            for j in (0,1):
                shape(a+(u-.065)*i,b+(v-.012)*j,.065,.012,accent)
                shape(a+(u-.009)*i,b+(v-.095)*j,.009,.095,accent)
    elif kind == "panels":
        a=.02
        for j in range(3):
            u = .41 if j==2*end else .255
            shape(a,.09,u,.82,ink,.94 if j==2*end else .20)
            shape(a,.09,u,.017,accent)
            a+=u+.02
    elif kind == "bars":
        for i, (p,q) in enumerate(zip((.42,.68,.35,.54,.26),(.33,.40,.62,.72,.85))):
            v=q if end else p
            shape(.06+i*.18,.91-v,.148,v,accent if i==(4 if end else 1) else ink,.89)
        shape(.04,.93,.91,.009,ink)
    elif kind == "scan":
        a=.41 if not end else .66
        for i in range(8):
            r=.023*i
            poly([(a-r,.1),(a-r+.023,.1),(a-r-.055,.90),(a-r-.078,.90)],accent,.22-.025*i)
        poly([(a,.1),(a+.014,.1),(a-.064,.90),(a-.078,.90)],ink)
    elif kind == "brush":
        for j, (length,alpha) in enumerate(((.78,.14),(.69,.27),(.86,.86),(.79,.92),(.66,.45),(.60,.16))):
            b=.34+j*.046
            a=.056+abs(3-j)*.012
            k=length*(1 if end else .66)
            # 两态保持相同的顶点顺序，飞白随笔锋横向舒展。
            trail=[(a+k*t/18,b-.108*t/18+.014*math.sin(2*t+j)) for t in range(1,19)]
            tail=[(a+k*t/18,b+.097-.165*t/18+.011*math.cos(3*t+j)) for t in range(16,0,-1)]
            poly([(a,b+.02),*trail,*tail,(a+.012,b+.085)],ink,alpha)
        circ(.66+.235*end,.62,.109,accent)
    elif kind == "comb":
        for j in range(7):
            height = (.94 - .085*j) if not end else (.43 + .085*j)
            a = .036 + j*.115 + end*.14
            shape(a, (1-height)/2, .09, height, ink if j != 3 else accent, .4+.085*j)
    elif kind == "type":
        size=min(h*.63,w/(len(word)*1.7))
        for i, ch in enumerate(word):
            pos=.5+(i-(len(word)-1)/2)*size*(1.09 if end else 1.58)/w
            sh=shape(pos-size*.55/w,.06,size*1.1/w,.88,None)
            tf=sh.text_frame
            tf.margin_left=tf.margin_top=tf.margin_right=tf.margin_bottom=0
            tf.auto_size=MSO_AUTO_SIZE.NONE
            tf.word_wrap=False
            tf.vertical_anchor=MSO_ANCHOR.MIDDLE
            p=tf.paragraphs[0]
            p.alignment=PP_ALIGN.CENTER
            r=p.add_run()
            r.text=ch
            _set_run_font(r,font)
            r.font.size=Pt(size*min(sx,sy)/12700)
            r.font.color.rgb=RGBColor.from_string(accent if end and i==len(word)-1 else ink)
    return len(objects)
