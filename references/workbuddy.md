# 在 WorkBuddy 制作和交付

## 安装到 WorkBuddy 桌面版

1. 从 [GitHub Release](https://github.com/huaian1124/yf-ppt/releases/latest) 下载 `yf-PPT-WorkBuddy.zip`。
2. 打开「专家·技能·连接器 → 技能 → 添加技能 → 上传技能」，选择 ZIP 文件。在「已安装」里查看 `yf-ppt` 并启用。
3. 新建「这台电脑」任务，选择放演示项目的工作空间。通过输入框的「+ → 技能」选择 `yf-ppt`，例如「用 yf-PPT 把这份材料做成 6 页可编辑 PPT，原生数据图表放在第 4 页」。

也可把通用 ZIP 解压后的完整 `yf-ppt` 文件夹放到 `~/.workbuddy/skills/`，然后打开新任务。更新时应用同一种安装方式，使用新版文件夹，现有演示项目可继续打开。

## 执行与预览

1. 从本次加载的 `SKILL.md` 所在目录定位 `scripts/`、`engine/` 和 `references/`。使用工作空间内的目录保存资料、副本和演示项目。在任务实际使用的终端运行 `python "<技能目录>/scripts/doctor.py" --json`。Windows 上若 `python` 解析到 Microsoft Store，可以改用项目虚拟环境的 `Scripts/python.exe`；安装和浏览器配置见[通用安装说明](install.md)。
2. 按主技能选择新建可编辑稿、套用原有模板或离线网页路线。本机缺少浏览器或 Python 库时，可先准备内容和网页。需要复制完整项目到其他机器时，一起保留 `yf-deck.json`、`web/` 和 `assets/`。已有封面或示意图可以复用，需要新配图时使用当前任务可用的生图功能。
3. 编译并核验后，将 `dist/deck.pptx` 放在当前工作空间，通过对话里的文件链接或右侧「产物 / 文件夹」打开。交网页时给 `dist/deck.html`，需要对照选稿时让用户用桌面浏览器打开项目根目录的 `review.html`。发文件前确认路径存在并能打开，旧版文件的状态以预览台为准。

在「云电脑」使用时，工作空间、Python 和浏览器是远程环境的一份独立配置，先在该任务重新执行自检，再运行导出。

[WorkBuddy 技能导入](https://www.codebuddy.cn/docs/workbuddy/From-Beginner-to-Expert-Guide/Function-Description/Skills-Market) · [查看任务产物](https://www.codebuddy.cn/docs/workbuddy/Results)
