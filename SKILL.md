---
name: yf-ppt
description: 制作和修改可编辑 PPT、PPTX、幻灯片及演示文稿（slides / presentation / deck）。适用于答辩、汇报、路演、模板填充、整稿翻新、原生转场、结构检查和离线网页演示。
license: MIT
metadata:
  version: "2.15.0"
---

# yf-PPT v2.15.0

> 按下表选入口，常规新建只读 [可编辑原生首稿](references/first-draft.md)。有模板先沿用，局部修改只碰指定范围。

先确定听众看完要做的决定。挑最难的一页，把结论、依据和适用范围放在能相互指认的位置。图上查得到标题中的数，原话留出处，估算留口径。现场稿先给看得清的变化，阅读稿补足原数。同类对照保留对齐。交付前分别核对网页、原生图表、工作簿和正文。未实测项单列。

| 场景 | 唯一入口（完整功能保留） |
| --- | --- |
| 新建 / 整稿翻新（可编辑原生 PPTX，逐页验收） | [可编辑原生首稿](references/first-draft.md) |
| 旧 PPTX 保留母版局部改页 / 只读结构验收 | [原生改稿与结构验收](references/native-pptx.md) |
| 纯网页放映 / 液态玻璃 / 离线 HTML 模板 | [网页与模板流程](references/web-slides.md) |
| 小组汇报 JSON（圆窗 + 双段收尾，支持 `--style cinema`） | [动态小组汇报](references/group-report.md) |
| 既有 PPTX 原生平滑改版（无视频） | [原生平滑改版](references/morph-dynamic.md) · [全稿原生动态换页](references/native-motion.md) |
| 1080p 120fps 内嵌视频 / 镂空卡 / 棱柱章节转场 | [电影级原生改版](references/cinematic.md) · [高刷视频素材](references/high-motion.md) |
| 纯静态导出 / 生图选稿还原 | [设计、还原与导出](references/create-deck.md) |

## 核心红线（6 条）

1. **原生联动与语义**。默认每对相邻可见页用同名可编辑对象延续视线，核对起点/终点及单位一致（避免同名单位错配，有意计数器可标 `yf-counter=1`）。常规稿禁 3D `prism`，百叶 `blinds` 仅限首尾共 ≤2 次。静态稿、原模板（`--delivery-mode static|template`）及局改按用户范围执行。
2. **读图、改数与局部背景**。优先品牌、材料本色与[图表标注](references/chart-delivery.md)（改数快照 diff 提示过时说明/讲稿，计数图区分 `0`/缺测/闭馆，绝不误改未标记原文）。正文目标 4.5∶1、细线/图形边界 3.0∶1，仅对复杂底板按需采样定位区域，无法还原底色不编分数。逐页看最终 PPTX 并按真实客户端路径试播，不虚报帧率。
3. **字号与清晰度**。1920×1080 下正文（含组内、表格、继承样式及短正文）≥28px（14pt）。纯页码和非关键页脚建议 ≥22px（11pt）。全屏图优先 2560×1440，检查裁切放大后的有效像素。
4. **收尾**。用有依据的决定、问题或原话回应开场。多页稿避免空致谢。按材料选 `smart_finale` 的 `decision`、`defense` 或 `essay`，保留原字段校验。
5. **防覆盖**。已有 PPTX、ZIP 和编号图先核回执。手工改稿用 `--out-name` 另存，局部选图用独立的 `--out-dir` 或 `--out-zip`。导出与预览保留原子事务。
6. **异常排查**。渲染、字体、浏览器或检查问题见[修复索引](references/repair.md)。

进阶与环境：[旗舰审美手册](references/aesthetic-mastery.md) · [Antigravity](references/antigravity.md) · [安装](references/install.md) · [DeepSeek Harness](references/deepseek-harness.md) · [WorkBuddy](references/workbuddy.md)
