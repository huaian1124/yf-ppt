"""首稿审美红线正则、色相聚类、套娃/留白检测与工艺建议汇总（由 verify_first_draft 拆出）。"""
from __future__ import annotations

from pathlib import Path
import re
import sys

from pptx.enum.shapes import MSO_SHAPE_TYPE

_SCRIPT_DIR = Path(__file__).resolve().parent
if str(_SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(_SCRIPT_DIR))
from _motion_rules import NS, hidden
from motion_kit.palette import hex_to_oklch, wcag_contrast

TOOL_LEAK_RE = re.compile(
    r"(?i)\b(?:yf-?ppt|placeholder|todo)\b|"
    r"(?<!product\s)(?<!live\s)(?<!tech\s)(?<!feature\s)\bdemo\b(?!\s*day\b)|"
    r"(?:模板|工具|版本|极简)自测|自测\s*[·:：]|极简样例|待补充|占位文字|"
    r"\bv\d+\.\d+\.\d+\s*(?:内部)?(?:草稿|自测|测试版|样例|模板|demo)\b|"
    r"(?:yf-?ppt|技能|模板|草稿|自测)[^\n]{0,12}\bv\d+\.\d+\.\d+\b"
)
STANDALONE_SEMVER_RE = re.compile(r"(?i)\bv\d+\.\d+\.\d+\b")
SRC_SIZE_TAG_RE = re.compile(r"\byf-src-size=(\d+)x(\d+)\b")
EFF_SIZE_TAG_RE = re.compile(r"\byf-eff-size=(\d+)x(\d+)\b")
FINALE_DESCR_RE = re.compile(r"\byf-finale=(decision|defense);role=([a-z-]+)(?:;idx=(\d+))?")
EMPTY_ACTION_PLACEHOLDER_RE = re.compile(r"未提供有效行动项|待补充具体行动项")
EMOJI_RE = re.compile(r"[\U0001F300-\U0001FAFF\u2600-\u26FF\u2700-\u27BF]")
CLICHE_NAME_RE = re.compile(
    r"(?i)\b(?:sarah\s+chen|marcus\s+chen|alex\s+rivera|emily\s+zhang|elena\s+rostova|john\s+doe|jane\s+doe|acme\s+corp|techcorp|innovatex)\b|某某科技|示例有限公司"
)
# 中英盘古空格检测：仅匹配中文与 3+ 字母英文单词紧密粘连（天然豁免 AI/3C/ROS2/1080p/2026年 等工程写法）
CJK_LATIN_STICKY_RE = re.compile(r"[\u4e00-\u9fff][A-Za-z]{3,}(?![0-9])|(?<![A-Za-z0-9])[A-Za-z]{3,}[\u4e00-\u9fff]")
CN_STEP_MAP = {"一": 1, "二": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9}
CN_STEP_RE = re.compile(r"第([一二三四五六七八九\d])[步章]")
# v2.6.0 尾页防呆门禁：通用干瘪致谢页 + 严谨业务汇报误套抒情/空白尾页
GENERIC_THANK_YOU_RE = re.compile(
    r"(?i)^(?:感谢(?:观看|聆听|各位|大家|评委|老师|指导|支持)?|谢谢(?:大家|观看|聆听|各位|评委)?|"
    r"敬请(?:批评)?指正|批评指正|汇报完毕|演示完毕|报告完毕|"
    r"thank\s*you(?:\s*(?:all|very\s*much|for\s*(?:watching|listening)))?|"
    r"thanks(?:\s*for\s*(?:watching|listening))?|q\s*&\s*a|the\s*end)[!！。.\s·—\-]*$"
)
PAGE_NUM_STRIP_RE = re.compile(r"(?i)(?:^|[\s·|—\-])(?:p\s*\d+|0?\d+\s*/\s*0?\d+|第\s*\d+\s*页)(?=$|[\s·|—\-])")
STRICT_BUSINESS_RE = re.compile(
    r"(?i)立项|预算|季度复盘|月度复盘|半年度复盘|年度经营|财报|架构评审|方案评审|需求评审|经营分析|运营复盘|排期评审|"
    r"\b(?:okr|kpi|budget|q[1-4]\s*review|roadmap\s*review|launch\s*plan)\b"
)
NON_BUSINESS_EXEMPT_RE = re.compile(
    r"(?i)答辩|论文|毕设|毕业设计|职业规划|大赛|竞赛|竞聘|发布会|品牌故事|演讲|盛典|\b(?:thesis|defense|keynote|ted|manifesto)\b"
)
# 业务决策尾页必须命中实质行动/决策语义词，孤立日期（如 04/04 或 5月）不得单独充当行动证据
DECISION_ACTION_SIGNAL_RE = re.compile(
    r"(?i)下一步|行动|负责|节点|排期|拍板|决策|审批|预算|里程碑|推进|计划|落地|风险|诉求|结论|"
    r"\b(?:next\s*steps?|action|owner|due|eta|decision|milestone)\b"
)
# 配色和布局是编辑建议。确定的格式与内容问题由严格检查阻断。
BLOCKING_AESTHETIC_FLAGS = frozenset({
    "tool-or-demo-leak",
    "small-body-font",
    "ai-cliche-names",
    "low-contrast-native-text",
    "generic-thank-you-finale",
    "finale-scene-mismatch",
})


def _slide_polarity(slide, slide_w: int, slide_h: int) -> str:
    """结合原生背景实色或全画布底板矩形推导单页深/浅极性。"""
    bg_hex = None
    bg_clr = slide._element.find("p:cSld/p:bg/p:bgPr/a:solidFill/a:srgbClr", NS)
    if bg_clr is not None and bg_clr.get("val"):
        bg_hex = bg_clr.get("val")
    for sh in slide.shapes:
        if sh.left <= slide_w * 0.02 and sh.top <= slide_h * 0.02 and sh.width >= slide_w * 0.94 and sh.height >= slide_h * 0.94:
            if sh._element.tag.endswith("}sp") and not (sh.has_text_frame and sh.text.strip()):
                c = sh._element.find("p:spPr/a:solidFill/a:srgbClr", NS)
                if c is not None and c.get("val"):
                    bg_hex = c.get("val")
                    break
    if not bg_hex:
        return "dark"
    return "dark" if hex_to_oklch(bg_hex)[0] < 0.50 else "light"


def _has_three_equal_cards(slide, slide_w: int, slide_h: int) -> bool:
    """检测同页是否存在 3 张等宽水平并排卡片骨架。"""
    cards = []
    for sh in slide.shapes:
        if hidden(sh) or sh.shape_type == MSO_SHAPE_TYPE.PICTURE or sh.name.startswith("!!"):
            continue
        if not sh._element.tag.endswith("}sp"):
            continue
        wr, hr = sh.width / max(1, slide_w), sh.height / max(1, slide_h)
        if 0.17 <= wr <= 0.36 and 0.18 <= hr <= 0.72:
            # 跳过纯无填充纯文本框（只抓带底色/描边的卡片容器）
            sp_pr = sh._element.find("p:spPr", NS)
            has_box = sp_pr is not None and (
                sp_pr.find("a:solidFill", NS) is not None
                or sp_pr.find("a:gradFill", NS) is not None
                or sp_pr.find("a:ln/a:solidFill", NS) is not None
            )
            if has_box:
                cards.append((sh.left, sh.top, sh.width, sh.height))
    if len(cards) < 3:
        return False
    for i, (_, top_i, w_i, _) in enumerate(cards):
        group = [
            c for c in cards
            if abs(c[1] - top_i) <= slide_h * 0.05 and abs(c[2] - w_i) <= max(1, w_i) * 0.12
        ]
        # 去重重叠边框（按 X 坐标相距 >= 0.12W）
        xs = sorted(g[0] for g in group)
        distinct = 0
        last_x = -slide_w
        for x in xs:
            if x - last_x >= slide_w * 0.12:
                distinct += 1
                last_x = x
        if distinct == 3:
            return True
    return False


_MONO_OR_MATH_FONT_RE = re.compile(
    r"(?i)(?:mono|code|courier|consolas|menlo|monaco|cascadia|math|stix|symbol|wingding|webding)"
)
_CJK_FONT_HINT_RE = re.compile(
    r"[\u4e00-\u9fff]|(?:pingfang|hiragino|songti|heiti|kaiti|fangsong|simhei|simsun|yahei|"
    r"noto\s*(?:sans|serif)\s*(?:sc|tc|cjk)|source\s*han|alibaba|misans|harmonyos|opposans|"
    r"dengxian|youyuan|stsong|stheiti|stkaiti|stfangsong|lxgw|fz[a-z])",
    re.I,
)
_FONT_WEIGHT_SUFFIX_RE = re.compile(
    r"(?i)(?:[\s\-_]+(?:extra\s*|semi\s*|ultra\s*|demi\s*)?"
    r"(?:thin|hairline|light|regular|normal|book|medium|bold|heavy|black|italic|oblique|"
    r"condensed|narrow|extended|w[1-9]|pro|std|vf))+$"
)


def _normalize_font_family(raw: str | None) -> str:
    s = str(raw or "").strip()
    if not s or s.startswith("+"):
        return ""
    cleaned = _FONT_WEIGHT_SUFFIX_RE.sub("", s).strip()
    return cleaned or s


def _cluster_circular_hues(hues: list[float], threshold_deg: float = 30.0) -> int:
    if not hues:
        return 0
    pts = sorted(h % 360.0 for h in hues)
    groups: list[list[float]] = [[pts[0]]]
    for h in pts[1:]:
        if h - groups[-1][-1] < threshold_deg:
            groups[-1].append(h)
        else:
            groups.append([h])
    if len(groups) >= 2 and (groups[0][0] + 360.0 - groups[-1][-1]) < threshold_deg:
        groups[0] = groups[-1] + groups[0]
        groups.pop()
    return len(groups)


def _foreground_union_ratio(
    boxes: list[tuple[float, float, float, float]],
    slide_w: float,
    slide_h: float,
    gx: int = 48,
    gy: int = 27,
) -> float:
    if not boxes or slide_w <= 0 or slide_h <= 0:
        return 0.0
    covered: set[int] = set()
    for left, top, width, height in boxes:
        ix1 = max(0.0, left)
        iy1 = max(0.0, top)
        ix2 = min(slide_w, left + width)
        iy2 = min(slide_h, top + height)
        if ix2 <= ix1 or iy2 <= iy1:
            continue
        c0 = max(0, min(gx - 1, int(ix1 * gx / slide_w)))
        c1 = max(c0 + 1, min(gx, int((ix2 * gx + slide_w - 1e-6) / slide_w)))
        r0 = max(0, min(gy - 1, int(iy1 * gy / slide_h)))
        r1 = max(r0 + 1, min(gy, int((iy2 * gy + slide_h - 1e-6) / slide_h)))
        for rr in range(r0, r1):
            base = rr * gx
            for cc in range(c0, c1):
                covered.add(base + cc)
    return len(covered) / float(gx * gy)


def _detect_nested_or_many_cards(
    leaf_shapes: list[tuple],
    slide_w: float,
    slide_h: float,
) -> tuple[bool, int]:
    cards: list[tuple[float, float, float, float]] = []
    for sh, al, at, aw, ah in leaf_shapes:
        name = str(getattr(sh, "name", "") or "")
        if (
            sh.has_chart
            or sh.has_table
            or sh.shape_type == MSO_SHAPE_TYPE.PICTURE
            or name.startswith(("!!", "diag-", "advchart-"))
            or "diagram" in name.lower()
        ):
            continue
        if not sh._element.tag.endswith("}sp"):
            continue
        wr = aw / max(1.0, slide_w)
        hr = ah / max(1.0, slide_h)
        if wr >= 0.92 and hr >= 0.92:
            continue
        if wr < 0.06 or hr < 0.04:
            continue
        sp_pr = sh._element.find("p:spPr", NS)
        if sp_pr is None:
            continue
        prst_el = sp_pr.find("a:prstGeom", NS)
        prst = prst_el.get("prst", "") if prst_el is not None else ""
        if prst and prst not in ("rect", "roundRect", "snip1Rect", "snip2SameRect", "round2SameRect", "round1Rect"):
            continue
        has_box = (
            sp_pr.find("a:solidFill", NS) is not None
            or sp_pr.find("a:gradFill", NS) is not None
            or sp_pr.find("a:ln/a:solidFill", NS) is not None
        )
        if has_box:
            cards.append((al, at, aw, ah))
    tol_x = slide_w * 0.01
    tol_y = slide_h * 0.01
    has_nesting = False
    for i, (ax, ay, aw, ah) in enumerate(cards):
        area_a = aw * ah
        for j, (bx, by, bw, bh) in enumerate(cards):
            if i == j:
                continue
            area_b = bw * bh
            if area_b >= area_a * 0.85:
                continue
            if (
                bx >= ax - tol_x
                and by >= ay - tol_y
                and bx + bw <= ax + aw + tol_x
                and by + bh <= ay + ah + tol_y
            ):
                has_nesting = True
                break
        if has_nesting:
            break
    return has_nesting, len(cards)


def _ink_on(fill, background, timed):
    """只合成可确定的字色与纯色底。主题色、颜色变换及动画隐藏态需看成图。"""
    color = fill.find("a:srgbClr", NS)
    if color is None or not color.get("val"):
        return None
    fg = color.get("val").strip()
    if not len(color):
        return fg
    alpha = color.find("a:alpha", NS)
    if alpha is None or len(color) != 1:
        return None
    raw = alpha.get("val", "")
    try:
        opacity = float(raw[:-1]) / 100 if raw.endswith("%") else int(raw) / 100000
        if not 0 <= opacity <= 1 or (timed and not opacity):
            return None
        pairs = zip(bytes.fromhex(fg), bytes.fromhex(background.lstrip("#")))
        return bytes(round(a * opacity + b * (1 - opacity)) for a, b in pairs).hex()
    except ValueError:
        return None



def collect_craft_advisories(
    *,
    flat_hierarchy_pages: list[str],
    cjk_families: dict[str, str],
    latin_families: dict[str, str],
    accent_fill_hues: list[float],
    nested_card_pages: list[str],
    cramped_pages: list[str],
    flag_fn,
) -> list[dict]:
    """汇总 v3.1+ 非阻断高审美工艺建议（零误伤极简高审美页，绝不阻断 --strict-aesthetic）。"""
    advisories: list[dict] = []

    def _add(code: str, message: str, detail: list[str] | None = None) -> None:
        flag_fn(code, message)
        advisories.append({"code": code, "message": message, "items": detail or []})

    if flat_hierarchy_pages:
        _add(
            "flat-type-hierarchy",
            f"内页字号阶梯偏平（{', '.join(flat_hierarchy_pages[:5])}，最大字号/正文基准 < 1.45×），建议拉开主标题与正文层级。",
            flat_hierarchy_pages,
        )
    if len(cjk_families) > 2 or len(latin_families) > 3:
        fam_list = (list(cjk_families.values())[:4] + list(latin_families.values())[:4])[:6]
        _add(
            "excessive-font-families",
            f"全稿字体族偏杂（中文 {len(cjk_families)} 族 / 西文 {len(latin_families)} 族：{', '.join(fam_list)}），建议收敛至 ≤2 族中文与 ≤3 族西文。",
            fam_list,
        )
    accent_hue_groups = _cluster_circular_hues(accent_fill_hues, 30.0)
    if accent_hue_groups > 2:
        _add(
            "random-accent-colors",
            f"非图表图形出现 {accent_hue_groups} 组高饱和彩色填色色相（>2 组），建议收敛为 1 主强调色 + 低饱和中性底。",
            [f"{accent_hue_groups} hue groups"],
        )
    if nested_card_pages:
        _add(
            "nested-card-boxes",
            f"检测到容器套娃或单页卡片过多（{', '.join(nested_card_pages[:5])}），建议去掉多余边框，改用留白与 1px 发丝线分组。",
            nested_card_pages,
        )
    if cramped_pages:
        _add(
            "cramped-whitespace",
            f"画面呼吸留白偏紧（{', '.join(cramped_pages[:5])}），建议精简文本或拆页释放安全边与留白。",
            cramped_pages,
        )
    return advisories
