# yf-PPT v2.9.0

yf-PPT 是一项开源演示制作 Agent Skill。v2.9.0 针对 v2.8.0 深度复审暴露的 **9 组高危边界与一致性问题**完成全面封口：① **零误删与双预览统一事务**：`export_images.py` 仅清理「同目录 + 清单在册 + 内容未手工修改」旧图，保护 `99.png` 与换目录/手工改图；`build.py` 将成品、`web/.yf-preview.html` 与 `review.html` 合并进单次原子提交，且二次故障时保留备份并写出恢复清单；`images.pptx.yf.json` 与 `images.zip.yf.json` 双后缀解耦互不覆盖；② **三端同序与标准库兼容**：预览、组图导出与校验共用纯标准库 `resolve_deck_reference_images`（交换 `slides` 顺序即刻识别并按新顺序打包），延迟导入 Pillow 恢复 `python -S` 纯标准库 `--html-only` 导出；③ **尾页/字号/分辨率与发布门禁全面收紧**：逐项严审决策/答辩数据类型与必填项（覆盖单页与多页）、铺满裁切按有效宽防超宽图虚抬并取消 400px 极小图豁免、解析继承字号与短正文及英文致谢、`tests/run_all.py` 完整解析 Node `skipped/cancelled/todo` 计数。

## 能做什么

| 我想做什么 | 对应流程 |
| --- | --- |
| 从零做一份可编辑的答辩或汇报 PPT | 默认按题材组织版式与跨页动作。首稿以原生对象连续换页，文字、表格和数据图表可编辑，无需播放视频。 [可编辑原生首稿](references/first-draft.md) |
| 沿用学校模板，或只改旧 PPT 中指定的页 | 在副本上用 PPT Master 处理原生对象，并回读母版、布局、图表和未编辑页。 |
| 做动态小组汇报，或把封底做成结论与下一步 | 生成原生分瓣圆窗、同章 Morph 和两段结尾。附原创可重生成样稿、静态版和视频封底流程。 [动态小组汇报](references/group-report.md) |
| 给已有 PPT 做连贯的平滑翻页 | 先诊断原稿，再在新 PPTX 中重建跨页锚点和页内节奏。保留文字、图表、备注和隐藏页。 [原生 Morph 流程](references/morph-dynamic.md) |
| 做电影级高刷的硬件展示、科研汇报或产品发布 | 用原生棱柱和 Morph 衔接章节，给内容页加真 Alpha 镂空卡，为封面封底嵌入静音循环视频。默认 720p 60 fps，可选 1080p 120 fps。 [电影级原生改版](references/cinematic.md) |
| 做全稿原生动态换页 | 圆环拆分、摆光揭幕、固定窗景贯穿相邻幻灯片。放映端按原生 Morph 转动、移动和缩放对象。附无视频可编辑样稿。 [全稿原生动态换页](references/native-motion.md) |
| 生成高刷视频素材 | 对指定图片逐帧生成 1920×1080、120 fps 的静音视频，可用于明确需要视频背景的页面。 [高刷视频素材](references/high-motion.md) |
| 检查别人交的 PPT 是否可编辑，或确认改稿动了哪些页 | 逐页统计原生对象和内嵌图表数据。对照原稿可报告改动、增删和重排，并校验改稿是否超出约定页码。 |
| 做浏览器里的演示 | 按讲稿选择 3D、2.5D 或轻量 2D。可为照片封面添加液态玻璃，生成可独立离线放映的 HTML。支持对已有 HTML 只替换讲稿节点。 [网页与模板工作流](references/web-slides.md) |

## 安装和验证

从 [GitHub Releases](https://github.com/huaian1124/yf-ppt/releases/latest) 下载对应的发行包。

| 工作台 | 发行包与安装方式 |
| --- | --- |
| Codex、Claude Code 和其他 Agent Skills 工作台 | 解压 `yf-PPT.zip`，将 `yf-ppt` 目录放进[技能目录](references/install.md)。 |
| DeepSeek Harness | 用 `dsh-yf-ppt-2.9.0.tgz` 安装到目标 Profile，也可将通用 ZIP 解压到技能目录。见 [Harness 工作流](references/deepseek-harness.md)。 |
| WorkBuddy 桌面版 | 在技能页上传 `yf-PPT-WorkBuddy.zip`。本地目录、依赖检查和成品预览见 [WorkBuddy 工作流](references/workbuddy.md)。 |
| Antigravity | 解压 `yf-PPT-Antigravity.zip` 到当前项目文件夹。见 [Antigravity 安装与运行](references/install.md#antigravity)。 |
| 豆包工作电脑版 | 在「插件·技能·伙伴 → 技能 → 添加 → 上传技能」选择 `yf-PPT-Doubao.zip`。见 [豆包工作安装与运行](references/install.md#豆包工作)。 |

新工作台可以运行 `python "<技能目录>/scripts/setup_runtime.py" "<项目目录>"`。只验收 PPTX 时加 `--mode inspect`，新建可编辑 PPTX 时加 `--mode build`，电影级改版时加 `--mode cinematic`。默认模式也会准备原模板引擎。之后使用初始化输出的 Python。 [首次使用与依赖](references/install.md#一次初始化)

可以说「用 yf-PPT 做动态小组汇报，用圆窗串联章节，最后两页提炼结论和下一步」。原模板改稿时同时提供源 `.pptx` 和要修改的页码。

## 出稿和升级

- 常规项目运行 `python "<技能目录>/scripts/build.py" first-draft "<项目目录>"`。有一处换页缺少实际运动的原生对象时，验收会指出相邻页。已导出的 PPTX 可以用 `scripts/verify_first_draft.py` 单独核验。
- 可用画幅包含 `16:9`、`4:3`、`3:4`、`9:16`、`1:1` 和自定义像素尺寸。竖屏图表可以直接使用实际画布上的像素坐标。
- 预览台用当前源码、素材、图表和备注确认可下载版本。看到待重新导出提示时，重新构建目标格式。旧项目的 `dist/` 里仍可手工打开上次成品。
- 承接同一份稿时保留 `yf-deck.json`、`web/` 和 `assets/`，换电脑后按需重新安装原字体。生图工具由各工作台提供，有已选封面和配图时可直接沿用。
- 可用 `python -X utf8 "<技能目录>/scripts/inspect_pptx.py" "改稿.pptx" --baseline "原稿.pptx" --allow-pages 2 5` 检查改动是否只涉及原稿第 2 和第 5 页。省去 `--allow-pages` 可查看全部差异，单独检查一份 PPTX 时也省去 `--baseline`。 [结构验收和页序约定](references/native-pptx.md#只读结构验收)
- 维护者可以从源码目录一键并发运行全量测试（自动路由 Playwright 并并发执行 Node 契约）：`python tests/run_all.py`（发布前必跑强门禁：`python tests/run_all.py --release-gate --runtime-python <path>`，强制零缺失依赖、零未调度、零跳过）。[发布验收与兼容范围](https://github.com/huaian1124/yf-ppt/releases/latest)会随版本更新。

## 许可与上游

本项目的新增工作流与脚本采用 [MIT](LICENSE)。[Oil Slide](https://github.com/oil-oil/oil-slide) 的内置脚本保留[上游许可](engine/LICENSE)。模板改稿使用初始化命令准备的 [PPT Master](https://github.com/hugohe3/ppt-master) 引擎。网页交付方式参考 [Frontend Slides](https://github.com/zarazhangrui/frontend-slides)。

逐页验收参考 Knowledge Cat PPT 的可编辑性报告，以及 Editable PPTX 对旧稿关系和母版的检查方式。 [Knowledge Cat PPT](https://github.com/gnipbao/knowledge-cat-ppt-skill) · [Editable PPTX](https://github.com/wuchichiumike/editable-pptx)
