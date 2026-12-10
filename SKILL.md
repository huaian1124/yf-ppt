---
name: yf-ppt
description: 制作 PPT、PPTX、幻灯片及演示文稿，用于答辩、汇报、路演和整稿翻新。默认交付按题材设计、全稿原生平滑换页、可编辑的 PPTX 首稿。也支持原模板和局部改稿、结构验收、离线 HTML 与指定视频素材。
license: MIT
metadata:
  version: "1.15.0"
---

# yf-PPT

- 常规新建 PPT 或全套翻新，从[可编辑原生首稿](references/first-draft.md)开始。把每页结论、版式和跨页主对象一起设计，沿页使用原生平滑切换。用 `build.py first-draft` 核验，再检查所有静态页和实际放映。资料足够时直接完成可用首稿。
- 用户指定静态 PPTX，用[设计、还原与导出](references/create-deck.md)和普通 `export`。指定网页放映或 HTML 模板时用[网页与模板流程](references/web-slides.md)交单文件离线 HTML。
- 新做小组汇报或答辩，需要圆窗目录、章节衔接和双段收尾，用[动态小组汇报](references/group-report.md)。可直接生成原生 PPTX。
- 用户要动态换页、全稿连续联动、分瓣旋转、摆光揭幕或固定窗景时，用[全稿原生动态换页](references/native-motion.md)。相邻页用同名可编辑对象联动，逐页动起来。要求原生转场时走无视频流程。
- 用户明确要内嵌视频时，用[电影级原生改版](references/cinematic.md)和[高刷视频素材](references/high-motion.md)。单做镂空章节卡、棱柱分章时，直接使用电影级原生流程的对应对象。
- 既有 PPTX 要做丝滑翻页、跨页元素连动、发布会式 Morph 或重做零碎动画，用[原生平滑改版](references/morph-dynamic.md)。先诊断再另存成品。单纯改字、换色、静态排版或导出视频按各自路线处理。
- 保留旧 PPTX 母版、版式、对象或只改指定页，用[原生改稿](references/native-pptx.md)。只检查对象和改动范围用[结构验收](references/native-pptx.md#只读结构验收)。

| 场景 | 网页风格 |
| --- | --- |
| 汇报、技术方案、设备未知或超过 15 页 | 2D 几何切割或图纸感 |
| 有优质照片的故事、产品与旅行 | 2.5D 分层，图质不足时用 2D |
| 照片上的封面、章节标题或关键数字需要液态玻璃质感 | 用[液态玻璃材质](references/web-slides.md#液态玻璃)衬托短文案 |
| 强概念开场或路演，设备性能已知 | 关键页用 3D，全篇统一转场节奏 |

一页一个结论，核准品牌素材、数字、单位与来源。填模板时以讲稿替换内容，保留原结构和动效。先读摘要并[修复问题](references/repair.md)，再查看实际成品。网页断网放映，检查 360、768、1280 宽度下的字、图及导航。

[安装与初始化](references/install.md) · [Harness](references/deepseek-harness.md) · [WorkBuddy](references/workbuddy.md)
