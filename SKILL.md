---
name: yf-ppt
description: 制作 PPT、PPTX、幻灯片及演示文稿，用于答辩、汇报、路演和整稿翻新。默认交付 2K 级清晰度、120fps 流畅、按题材匹配 5 大原生动态家族（剧场百叶×叠卡手风琴/极简工程电梯轨×正交视差/电影双幕推镜/光圈拨轮/按需折扇花瓣）与反 AI 味策展审美的可编辑 PPTX 首稿，同时完整支持原模板局部改稿、结构验收、离线 HTML 与高刷视频素材。
license: MIT
metadata:
  version: "2.7.0"
---

# yf-PPT v2.7.0

> 按需路由：**只读命中场景对应的 1 篇文档即可开工**，勿预读其余参考。常规新建/整稿翻新只读 [可编辑原生首稿](references/first-draft.md)。

| 场景 | 唯一入口（完整功能保留） |
| --- | --- |
| 新建/翻新（默认：1080p 120fps + 有机动态转场 + 可编辑字表图） | [可编辑原生首稿](references/first-draft.md) |
| 旧 PPTX 保留母版局部改页 / 只读结构验收 | [原生改稿与结构验收](references/native-pptx.md) |
| 网页放映 / 液态玻璃 / 离线 HTML 模板 | [网页与模板流程](references/web-slides.md) |
| 小组汇报 JSON（圆窗 + 双段收尾，支持 `--style cinema`） | [动态小组汇报](references/group-report.md) |
| 既有 PPTX 原生平滑改版（无视频） | [原生平滑改版](references/morph-dynamic.md) · [全稿原生动态换页](references/native-motion.md) |
| 1080p 120fps 内嵌视频 / 镂空卡 / 预烘焙暗角 | [电影级原生改版](references/cinematic.md) · [高刷视频素材](references/high-motion.md) |
| 纯静态导出 / 生图选稿还原 | [设计、还原与导出](references/create-deck.md) |

红线：禁 3D `prism` 硬盒与空壳顿挫；**禁每稿千篇一律套折扇/花瓣**（按题材从 5 大原生动效家族择优选配，百叶 `blinds` 仅限首尾 `<=2` 次）；禁 Tailwind/紫蓝渐变且禁无脑全篇套暖米白默认皮（7 套按题材策展色板含 `apple-keynote` + `extract_palette.py` 抽色，WCAG ≥4.5:1 自动数学校准）；同级要点优先 `.unified-panel` 发丝面板、中英混排加半角空格；**尾页由 AI 按题材自主三选一（支持 `smart_finale` `mode:"auto"|"decision"|"defense"|"essay"`：汇报→决策单 / 答辩→3项记忆锚 / 演讲→电影随笔，禁干瘪「感谢观看」与严谨汇报误套抒情）**；`1920×1080`（2×DPR 切片，全幅图 2K 须 `>=2560px`）正文 `>=28px(14pt)`；`build.py first-draft` 与 `verify_first_draft.py --strict-aesthetic` 统一阻断 7 项必过红线并区分静态预检与未实测帧率，异常查 [修复索引](references/repair.md)。

环境：[安装](references/install.md) · [DeepSeek Harness](references/deepseek-harness.md) · [WorkBuddy](references/workbuddy.md)
