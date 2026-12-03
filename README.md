# yf-PPT

yf-PPT 是一项开源的演示制作技能。给它资料、旧 PPT 或模板，说明交付要求，它会选择对应的制作流程。支持本地编辑和交付，也适合把已经完成的演示项目搬到新的工作台继续做。

## 能做什么

| 我想做什么 | 对应流程 |
| --- | --- |
| 从零做一份可编辑的答辩或汇报 PPT | 可先用 AI 做封面选稿，再逐页还原，导出原生文字、表格和数据图表。包含离线网页和设计稿对照预览。 |
| 沿用学校模板，或只改旧 PPT 中指定的页 | 在副本上用 PPT Master 处理原生对象，并回读母版、布局、图表和未编辑页。 |
| 做浏览器里的演示 | 生成独立 HTML，支持翻页和放映。需要动效时按网页路线制作和验证。 |

## 安装和验证

1. 从 [GitHub Releases](https://github.com/huaian1124/yf-ppt/releases/latest) 下载 `yf-PPT.zip`，解压到工作台的技能目录。Codex、Claude Code 和 DeepSeek Harness 的路径见[安装说明](references/install.md)。
2. 用准备制作时所用的 Python 执行 `python "<技能目录>/scripts/doctor.py"`。它会检查库、实际尝试启动 Chromium，并探测 PPTX 渲染工具。只导出单文件网页时，加 `--html-only`。
3. 在 Codex 里可以说「用 `$yf-ppt` 把这份材料做成可编辑的汇报 PPT，图表和讲者备注也要保留」。原模板改稿时同时提供源 `.pptx`，并写明要修改哪些页。

## 出稿和升级

- 可用画幅包含 `16:9`、`4:3`、`3:4`、`9:16`、`1:1` 和自定义像素尺寸。竖屏图表可以直接使用实际画布上的像素坐标。
- 预览台用当前源码、素材、图表和备注确认可下载版本。看到待重新导出提示时，重新构建目标格式。旧项目的 `dist/` 里仍可手工打开上次成品。
- 承接同一份稿时保留 `yf-deck.json`、`web/` 和 `assets/`，换电脑后按需重新安装原字体。生图工具由各工作台提供，有已选封面和配图时可直接沿用。
- 维护者可以从技能目录运行 `python -m unittest discover -s tests -v`。原生图表测试使用 `python-pptx`。[发布验收与兼容范围](https://github.com/huaian1124/yf-ppt/releases/latest)会随版本更新。

## 许可与上游

本项目的新增工作流与脚本采用 [MIT](LICENSE)。[Oil Slide](https://github.com/oil-oil/oil-slide) 的内置脚本保留[上游许可](engine/LICENSE)。模板改稿通过独立安装的 [PPT Master](https://github.com/hugohe3/ppt-master) 运行。网页交付方式参考 [Frontend Slides](https://github.com/zarazhangrui/frontend-slides)。
