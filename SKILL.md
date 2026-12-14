---
name: yf-ppt
description: 制作和修改可编辑 PPT、PPTX、幻灯片及演示文稿（slides / presentation / deck）。适用于答辩、汇报、路演、模板填充、整稿翻新、原生转场、结构检查和离线网页演示。
license: MIT
metadata:
  version: "2.19.0"
---

# yf-PPT v2.19.0

按任务只读相应入口。先保留用户模板、原话和改动范围。

翻页先从[原生翻页库](references/page-turns.md)按内容选择。默认以文字、框、纸页、线条或分栏接续，避免连续搬动上一页的图片。仅为讲解同一细节才做图片位移或变焦，一般控制在全稿页对的五分之一以内。不得突然切黑、闪白或跨屏飞入。回看实播中间帧，发现突变就重排，不能仅靠延长时间通过。

- 新建、整稿翻新用[可编辑首稿](references/first-draft.md)。先试最难的内页，按听众要做的判断安排标题、证据和限制。同类比较保持对齐，收尾回应开场。
- [原稿局改与检查](references/native-pptx.md) · [已有 PPTX 平滑改版](references/morph-dynamic.md) · [全稿换页](references/native-motion.md)
- [小组汇报](references/group-report.md) · [离线网页与液态玻璃](references/web-slides.md) · [静态稿、选图与还原](references/create-deck.md)
- [电影级改版](references/cinematic.md) · [1080p 120fps 视频素材](references/high-motion.md)

默认每对相邻可见页延续同一可编辑主体，核对位置和单位。常规稿禁 `prism`，`blinds` 只在首尾共至多两次。指定静态、原模板和局改按约定验收。

先排连续三页并看首帧、中间帧和落点。默认柔和，保留视线落点，一次只让一处明显变化。先缩短路径、减小尺度差，再调时长。换作品时可在固定画窗内交叠，另由题句或圈注接续。复核 `quality.motion_review` 的突变、换图与重复提示，联动覆盖率只证明有运动。详见[分镜与对照](references/native-motion.md#从参考到分镜)。

1920×1080 下正文、表格及关键短词 ≥28px（14pt），非关键页脚建议 ≥22px。全屏图优先 2560×1440，核对裁剪分辨率。正文对比目标 4.5∶1，关键线条 3∶1。核对去色图、[图表与讲稿](references/chart-delivery.md)，逐页看成图并试播，区分结构、兼容回退与实测帧率。

已有 PPTX、ZIP 和编号图先核回执。手工稿用 `--out-name` 另存，局部选图用独立 `--out-dir` 或 `--out-zip`。保留原子提交与回滚。

[审美手册](references/aesthetic-mastery.md) · [排障](references/repair.md) · [安装](references/install.md) · [Antigravity](references/antigravity.md) · [Harness](references/deepseek-harness.md) · [WorkBuddy](references/workbuddy.md)
