---
name: yf-ppt
description: 制作 PPT、PPTX、幻灯片与演示文稿（slides / presentation / deck），用于答辩、汇报、路演和整稿翻新。默认交付 2K 级清晰度、120fps 流畅、5 大原生动态家族、8 种原生图表与反 AI 味策展审美的可编辑 PPTX 首稿，同时完整支持原模板局部改稿、结构验收、离线 HTML 与高刷视频素材。
license: MIT
metadata:
  version: "2.12.0"
---

# yf-PPT v2.12.0

> 按需路由：**只读命中场景对应的 1 篇文档即可开工**，勿预读其余参考。常规新建/整稿翻新只读 [可编辑原生首稿](references/first-draft.md)。

| 场景 | 唯一入口（完整功能保留） |
| --- | --- |
| 新建 / 整稿翻新（默认：2K 清晰度 + 120fps + 5 大动效家族 + 8 种可编辑图表） | [可编辑原生首稿](references/first-draft.md) |
| 旧 PPTX 保留母版局部改页 / 只读结构验收 | [原生改稿与结构验收](references/native-pptx.md) |
| 纯网页放映 / 液态玻璃 / 离线 HTML 模板 | [网页与模板流程](references/web-slides.md) |
| 小组汇报 JSON（圆窗 + 双段收尾，支持 `--style cinema`） | [动态小组汇报](references/group-report.md) |
| 既有 PPTX 原生平滑改版（无视频） | [原生平滑改版](references/morph-dynamic.md) · [全稿原生动态换页](references/native-motion.md) |
| 1080p 120fps 内嵌视频 / 镂空卡 / 棱柱章节转场 | [电影级原生改版](references/cinematic.md) · [高刷视频素材](references/high-motion.md) |
| 纯静态导出 / 生图选稿还原 | [设计、还原与导出](references/create-deck.md) |

## 核心红线（6 条）

1. **动效边界**：常规首稿禁 3D `prism` 硬盒（仅 [电影级改版](references/cinematic.md) 按需使用）；按题材择一主家族，禁套娃折扇/花瓣，百叶 `blinds` 仅限首尾 `<=2` 次。
2. **审美与对比度**：禁 Tailwind/紫蓝渐变与无脑暖米白；7 套色板（含 `apple-keynote`）及显式 `bg` 保真且经双向 WCAG ≥4.5:1 校准（`python -S` 同效）；按章节切极性，优先 `.unified-panel` 发丝面板与盘古空格。
3. **字号与 2K**：`1920×1080` 下顶层/组合/表格/继承/短正文均 `>=28px(14pt)`；全屏图优先 2K，验收折算裁切与放大真实可见宽且取消 400px 豁免。
4. **智能尾页**：`smart_finale` 自主三选一（`decision`/`defense`/`essay`），严审原始类型并逐行核验，冲突字段向 `stderr` 提示；多页稿禁空致谢与严谨业务抒情尾页。
5. **防覆盖与事务**：既有 PPTX/ZIP/编号图先核对回执，手工改稿用 `--out-name` 另存；局部选图用独立 `--out-dir`/`--out-zip`；导出与 `preview` 走原子事务。
6. **异常排查**：渲染、字体、浏览器或门禁问题直查 [修复索引](references/repair.md)。

进阶与环境：[旗舰审美手册](references/aesthetic-mastery.md) · [Antigravity](references/antigravity.md) · [安装](references/install.md) · [DeepSeek Harness](references/deepseek-harness.md) · [WorkBuddy](references/workbuddy.md)
