# yf-PPT

yf-PPT 是一项开放的演示制作技能。给它资料、旧 PPT 或模板，说明交付要求，它会选择对应的制作流程。

| 我想做什么 | 对应流程 |
| --- | --- |
| 从零做一份可编辑的答辩或汇报 PPT | 可先用 AI 做封面选稿，再逐页还原，导出原生文字、表格和数据图表。包含离线网页和设计稿对照预览。 |
| 沿用学校模板，或只改旧 PPT 中指定的页 | 在副本上用 PPT Master 处理原生对象，并回读母版、布局、图表和未编辑页。 |
| 做浏览器里的演示 | 生成独立 HTML，支持翻页和放映。需要动效时按网页路线制作和验证。 |

在 GitHub Releases 下载 `yf-PPT.zip`，按[安装说明](references/install.md)解压并运行。Codex 支持显式调用 “用 `$yf-ppt` 做一份可编辑的 PPT”。兼容 Agent Skills 的工作台可以使用同一个目录包，构建取决于所在环境的 Python、浏览器与可选依赖。

本项目的新增工作流与脚本采用 [MIT](LICENSE)。[Oil Slide](https://github.com/oil-oil/oil-slide) 的内置脚本保留[上游许可](engine/LICENSE)。模板改稿通过独立安装的 [PPT Master](https://github.com/hugohe3/ppt-master) 运行。网页交付方式参考 [Frontend Slides](https://github.com/zarazhangrui/frontend-slides)。
