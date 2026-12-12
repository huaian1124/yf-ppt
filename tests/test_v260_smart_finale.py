"""v2.6.0 专项测试：AI 自主尾页路由器（smart_finale）与尾页防呆门禁。"""
from __future__ import annotations

import json
from pathlib import Path
import sys
import tempfile
import unittest

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Pt

REPO = Path(__file__).resolve().parents[1]
for _p in (REPO / "scripts", REPO / "engine" / "scripts"):
    if str(_p) not in sys.path:
        sys.path.insert(0, str(_p))

from html_to_pptx import _apply_slide_transition, audit_pptx_timing_xml
from motion_kit import apply_deck_motion_layers
from motion_kit.ooxml import infer_finale_mode, px
import verify_first_draft


def _set_solid_bg(slide, hex_color: str) -> None:
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor.from_string(hex_color.lstrip("#").upper())


def _add_clean_text(slide, x: float, y: float, w: float, h: float, text: str, pt: float, hex_color: str, *, bold: bool = False) -> None:
    tb = slide.shapes.add_textbox(px(x), px(y), px(w), px(h))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    r = p.add_run()
    r.text = text
    r.font.name = "Noto Sans SC"
    r.font.size = Pt(pt)
    r.font.bold = bold
    r.font.color.rgb = RGBColor.from_string(hex_color.lstrip("#").upper())


def _build_four_slide_deck(
    deck_dir: Path,
    *,
    deck_title: str,
    page_titles: list[str],
    page_bodies: list[str],
    palette_name: str,
    bg_hex: str,
    ink_hex: str,
    accent_hex: str,
    finale_layer: dict | None = None,
    finale_manual_texts: list[str] | None = None,
    finale_bg_hex: str | None = None,
) -> Path:
    """构造 4 页原生 Morph 合法演示稿用于精确校验尾页渲染与门禁行为。"""
    web_dir = deck_dir / "web"
    web_dir.mkdir(parents=True, exist_ok=True)
    (web_dir / "theme.json").write_text(
        json.dumps({"palette": palette_name}, ensure_ascii=False), encoding="utf-8"
    )

    prs = Presentation()
    prs.slide_width = px(1920)
    prs.slide_height = px(1080)
    blank = prs.slide_layouts[6]

    anchor_positions = [
        (1320, 220, 420, 320),
        (1240, 300, 480, 340),
        (1180, 200, 500, 380),
        (1480, 60, 280, 120),
    ]
    slides_meta = []
    for idx in range(4):
        sl = prs.slides.add_slide(blank)
        is_last = idx == 3
        cur_bg = finale_bg_hex if (is_last and finale_bg_hex) else bg_hex
        _set_solid_bg(sl, cur_bg)
        if idx > 0:
            _apply_slide_transition(sl, "morph", 760, native_morph=True)
        # 主角级 Morph 锚点（保证每页切换均有合法对象运动）
        ax, ay, aw, ah = anchor_positions[idx]
        if not (is_last and finale_layer and finale_layer.get("mode") == "decision"):
            box = sl.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, px(ax), px(ay), px(aw), px(ah))
            box.name = "!!hero-card"
            box.fill.solid()
            box.fill.fore_color.rgb = RGBColor.from_string(accent_hex.lstrip("#").upper())
            box.line.fill.background()
        else:
            # decision 模式自带纯底面板，用画布右下角轻锚点承接 Morph
            box = sl.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, px(1760), px(40), px(96), px(28))
            box.name = "!!hero-card"
            box.fill.solid()
            box.fill.fore_color.rgb = RGBColor.from_string(accent_hex.lstrip("#").upper())
            box.line.fill.background()

        if not is_last:
            _add_clean_text(sl, 120, 180, 960, 120, page_titles[idx], 32.0, ink_hex, bold=True)
            _add_clean_text(sl, 120, 340, 960, 180, page_bodies[idx], 16.0, ink_hex)
            slides_meta.append({"title": page_titles[idx]})
        else:
            if finale_manual_texts:
                for t_idx, txt in enumerate(finale_manual_texts):
                    _add_clean_text(sl, 140, 260 + t_idx * 130, 1100, 110, txt, 36.0 if t_idx == 0 else 16.0, ink_hex, bold=(t_idx == 0))
                slides_meta.append({"title": page_titles[idx]})
            else:
                slides_meta.append({"title": page_titles[idx], "motion_layers": [finale_layer] if finale_layer else []})

    meta = {"title": deck_title, "canvas": [1920, 1080], "slides": slides_meta}
    apply_deck_motion_layers(prs, meta, deck_dir)
    out = deck_dir / "deck.pptx"
    prs.save(out)
    return out


class SmartFinaleTests(unittest.TestCase):
    def test_infer_finale_mode_autonomous_scenes(self) -> None:
        cases = [
            # 答辩/竞赛优先（严防「职业规划大赛」被「规划」误吸进 decision）
            ("2027 全国大学生职业规划大赛 · 具身智能现场工程师", None, "defense"),
            ("基于多模态融合的硕士毕业论文答辩", None, "defense"),
            ("高级算法工程师内部竞聘述职", None, "defense"),
            # 严谨业务汇报/评审 → decision
            ("Q3 研发预算立项评审会", None, "decision"),
            ("华东区 2026 年度经营复盘与 Q4 排期", None, "decision"),
            ("核心交易网关架构方案评审", None, "decision"),
            # 公开演讲/发布会/品牌故事 → essay
            ("2027 新品全球发布会 Keynote", None, "essay"),
            ("深蓝计划 2027 新品全球发布会 声学降噪架构突破 全天候续航实测", None, "essay"),
            ("海洋保护年度公益纪录片分享", None, "essay"),
            ("一次关于长期主义的个人演讲", None, "essay"),
            # 交叉边界：业务评审含「发布」→ decision；答辩含「KPI」→ defense
            ("Q3 新品发布排期与预算立项评审", None, "decision"),
            ("基于 KPI 指标体系的供应链优化硕士毕业论文答辩", None, "defense"),
            # 结构化载荷优先推断
            ("年度品牌故事分享", {"actions": [{"action": "本周冻结规格", "owner": "PM", "due": "周五"}]}, "decision"),
            ("年度经营总结汇报", {"anchors": [{"value": "99.4%", "label": "产线实测良率"}]}, "defense"),
            # 显式指定最高优先级
            ("Q3 研发预算立项评审会", {"mode": "essay"}, "essay"),
        ]
        for ctx, layer, expected in cases:
            with self.subTest(ctx=ctx, layer=layer):
                mode, _reason = infer_finale_mode(ctx, layer)
                self.assertEqual(mode, expected)

    def test_smart_finale_auto_renders_decision_light_and_dark(self) -> None:
        for pol in ("light", "dark"):
            with self.subTest(polarity=pol), tempfile.TemporaryDirectory() as tmp:
                pptx_path = _build_four_slide_deck(
                    Path(tmp),
                    deck_title="Q3 算力平台预算立项评审",
                    page_titles=["Q3 算力平台预算立项评审", "当前算力缺口与瓶颈", "投入产出测算", "拍板结论与下一步"],
                    page_bodies=[
                        "本次立项申请预算 420 万元，目标覆盖 3 条核心推理产线。",
                        "高峰期排队耗时达到 18.4 秒，SLA 达标率降至 94.2%。",
                        "扩容 24 张加速卡后单次推理成本下降 31%，预计 8 个月回本。",
                    ],
                    palette_name="apple-keynote",
                    bg_hex="F5F5F7",
                    ink_hex="1D1D1F",
                    accent_hex="0062CE",
                    finale_layer={
                        "type": "smart_finale",
                        "mode": "auto",
                        "polarity": pol,
                        "headline": "建议本周批准 420 万预算并启动首批采购",
                        "summary": "首批 12 张卡于 10 月 15 日前上线，压测通过后再释放第二批资金。",
                        "actions": [
                            {"action": "签批立项预算与采购框架协议", "owner": "财务及研发负责人", "due": "本周五", "tag": "待拍板"},
                            {"action": "冻结集群接口与压测验收口径", "owner": "平台架构组", "due": "下周二", "tag": "执行"},
                            {"action": "完成首批 12 卡上线与延迟复测", "owner": "运维交付组", "due": "10 月 15 日", "tag": "验收"},
                        ],
                        "footer": "算力平台立项评审组  ·  04 / 04",
                    },
                )
                self.assertEqual(audit_pptx_timing_xml(pptx_path), [])
                res = verify_first_draft.audit(pptx_path, strict_aesthetic=True)
                self.assertTrue(res["ok"], f"{pol} 决策尾页未通过严格验收: {res['errors']}")
                self.assertEqual(res["warnings"], [], f"{pol} 决策尾页出现意外预警: {res['warnings']}")
                self.assertIn("decision_finale", res["quality"]["organic_primitives"])
                self.assertNotIn("low-contrast-native-text", res["quality"]["anti_ai_flags"])
                self.assertNotIn("finale-scene-mismatch", res["quality"]["anti_ai_flags"])

    def test_smart_finale_auto_renders_defense_and_essay(self) -> None:
        # 1. 答辩竞赛场景：自动识别为 defense
        with tempfile.TemporaryDirectory() as tmp:
            pptx_def = _build_four_slide_deck(
                Path(tmp),
                deck_title="全国大学生职业规划大赛 · 具身智能现场工程师",
                page_titles=["具身智能产线校准成长路径", "岗位痛点与实证数据", "个人落地成果", "答辩收束"],
                page_bodies=[
                    "面向汽车总装产线，深耕机械臂标定与视觉闭环控制 3 年。",
                    "产线换型平均停机 42 分钟，人工示教误差最高达 1.8 毫米。",
                    "已完成 2 套现场原型部署，将标定耗时由 42 分钟压至 11 分钟。",
                ],
                palette_name="ink-studio",
                bg_hex="151311",
                ink_hex="F4EFE6",
                accent_hex="C67B30",
                finale_layer={
                    "type": "smart_finale",
                    "mode": "auto",
                    "kicker": "DEFENSE ANCHOR · KEY TAKEAWAYS",
                    "line1": "立足真实产线",
                    "line2": "让每一次校准都有硬核实证",
                    "anchors": [
                        {"value": "99.4%", "label": "产线连续 72 小时实测良率"},
                        {"value": "-73%", "label": "换型标定停机耗时降幅"},
                        {"value": "3 项", "label": "已受理发明专利与现场样机"},
                    ],
                    "identity": "林致远 · 自动化工程学院 · 2027 职业规划大赛",
                    "page_tag": "04 / 04",
                },
            )
            self.assertEqual(audit_pptx_timing_xml(pptx_def), [])
            res_def = verify_first_draft.audit(pptx_def, strict_aesthetic=True)
            self.assertTrue(res_def["ok"], res_def["errors"])
            self.assertEqual(res_def["warnings"], [], res_def["warnings"])
            self.assertIn("defense_finale", res_def["quality"]["organic_primitives"])

        # 2. 品牌发布会场景：自动识别为 essay
        with tempfile.TemporaryDirectory() as tmp:
            pptx_essay = _build_four_slide_deck(
                Path(tmp),
                deck_title="深蓝计划 2027 新品全球发布会",
                page_titles=["深蓝计划 2027 新品全球发布会", "声学降噪架构突破", "全天候续航实测", "终章金句"],
                page_bodies=[
                    "历时 18 个月打磨新一代开放式声学腔体与超轻钛合金骨架。",
                    "实测低频漏音降低 22 分贝，整机重量仅 28.5 克。",
                    "连续通勤使用续航达到 14 小时，快充 10 分钟可用 3 小时。",
                ],
                palette_name="obsidian-brass",
                bg_hex="13161B",
                ink_hex="EDEAE4",
                accent_hex="C88A2E",
                finale_layer={
                    "type": "smart_finale",
                    "mode": "auto",
                    "pocket": "mid_left",
                    "kicker": "DEEP BLUE · 2027",
                    "line1": "安静的力量",
                    "line2": "让每一次出发更专注",
                    "sub": "把工程打磨藏进无感佩戴的细节里。",
                    "tl": "DEEP BLUE · KEYNOTE",
                    "tr": "04 / 04",
                    "bl": "深蓝声学实验室 · 2027 秋季发布",
                    "br": "—— 2027",
                    "stagger": True,
                },
            )
            self.assertEqual(audit_pptx_timing_xml(pptx_essay), [])
            res_essay = verify_first_draft.audit(pptx_essay, strict_aesthetic=True)
            self.assertTrue(res_essay["ok"], res_essay["errors"])
            self.assertEqual(res_essay["warnings"], [], res_essay["warnings"])
            self.assertIn("visual_essay_finale", res_essay["quality"]["organic_primitives"])

    def test_audit_catches_generic_thank_you_and_business_mismatch(self) -> None:
        # 1. 拦截干瘪「感谢观看」末页
        with tempfile.TemporaryDirectory() as tmp:
            pptx_ty = _build_four_slide_deck(
                Path(tmp),
                deck_title="年度设计体系分享",
                page_titles=["年度设计体系分享", "栅格规范统一", "无障碍对比度实测", "致谢"],
                page_bodies=[
                    "覆盖 12 个核心业务模块，组件复用率提升至 86%。",
                    "双栅格切分减少 40% 响应式断点回归缺陷。",
                    "全量文本对比度均通过 WCAG 4.5:1 自动化校验。",
                ],
                palette_name="apple-keynote",
                bg_hex="F5F5F7",
                ink_hex="1D1D1F",
                accent_hex="0062CE",
                finale_manual_texts=["感谢观看！", "04 / 04"],
            )
            res_ty = verify_first_draft.audit(pptx_ty, strict_aesthetic=True)
            self.assertFalse(res_ty["ok"], "严格模式应阻断干瘪感谢观看尾页")
            self.assertIn("generic-thank-you-finale", res_ty["quality"]["anti_ai_flags"])
            self.assertIn("generic-thank-you-finale", res_ty["rule_tiers"]["blocking"])

        # 2. 拦截严谨业务立项评审误套纯抒情鸡汤尾页
        with tempfile.TemporaryDirectory() as tmp:
            pptx_mis = _build_four_slide_deck(
                Path(tmp),
                deck_title="Q3 研发预算立项评审",
                page_titles=["Q3 研发预算立项评审", "性能压测数据", "成本测算明细", "结语"],
                page_bodies=[
                    "申请新增推理节点 16 台，预算总额 360 万元。",
                    "实测吞吐提升 2.4 倍，峰值 P99 延迟由 820ms 降至 210ms。",
                    "预计第四季度即可抵消 45% 第三方接口采购费用。",
                ],
                palette_name="apple-keynote",
                bg_hex="F5F5F7",
                ink_hex="1D1D1F",
                accent_hex="0062CE",
                finale_manual_texts=["向上的高度，源于向下的积累", "愿我们跨越山海，共同奔赴下一段征程。"],
            )
            res_mis = verify_first_draft.audit(pptx_mis, strict_aesthetic=True)
            self.assertFalse(res_mis["ok"], "严格模式应阻断严谨业务汇报误套抒情尾页")
            self.assertIn("finale-scene-mismatch", res_mis["quality"]["anti_ai_flags"])
            self.assertIn("finale-scene-mismatch", res_mis["rule_tiers"]["blocking"])

        # 3. 零误报边界：含 KPI 词的毕业论文答辩，末页走核心主张，不应误报 finale-scene-mismatch
        with tempfile.TemporaryDirectory() as tmp:
            pptx_ok = _build_four_slide_deck(
                Path(tmp),
                deck_title="基于 KPI 指标体系的供应链优化硕士毕业论文答辩",
                page_titles=["基于 KPI 指标体系的硕士毕业论文答辩", "实证数据集构建", "核心算法对比", "答辩结论"],
                page_bodies=[
                    "采集 38 家制造企业 5 年履约样本，构建 14 项核心特征。",
                    "改进模型将库存周转预测误差降低 18.6%。",
                    "消融实验验证多阶段约束模块贡献 62% 的精度增益。",
                ],
                palette_name="warm-editorial",
                bg_hex="F6F2EA",
                ink_hex="1D1916",
                accent_hex="B84A27",
                finale_manual_texts=["以数据实证支撑供应链韧性建模", "核心成果：预测误差降 18.6%，开源代码与数据集 1 套。"],
            )
            res_ok = verify_first_draft.audit(pptx_ok, strict_aesthetic=True)
            self.assertTrue(res_ok["ok"], res_ok["errors"])
            self.assertNotIn("finale-scene-mismatch", res_ok["quality"]["anti_ai_flags"])
            self.assertNotIn("generic-thank-you-finale", res_ok["quality"]["anti_ai_flags"])


if __name__ == "__main__":
    unittest.main()
