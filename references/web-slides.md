# 网页演示

用户明确需要离线 HTML、浏览器放映、触屏翻页或网页动效时走本路线。新制可编辑 PPTX 仍按新建路线导出，保留旧稿母版和原生对象的修改走原生编辑路线。从旧 PPTX 重做网页时，可以抽取文字、表格和图片，按原页序重排。网页里的布局与动效需要单独验收。

## 设计与制作

1. 先确定放映场景、页数与信息密度。现场讲解用大字和单页一个重点，独立阅读稿补足数据单位与来源。默认 16:9，按用户指定画幅设置固定画布，桌面和手机等比缩放舞台。
2. 共享主题写入 `web/theme.json`，分页内容写入 `web/slides/sNN.html`，相应标题和备注记录在 `yf-deck.json`。用真实 HTML 文本、语义表格和图元。图片放到项目目录，CSS 和脚本内联，字体使用系统回退或许可允许的内嵌字体。
3. 静态选 `motion: "none"`。用户需要动效时选 `"refined"` 或 `"cinematic"`。按讲述节奏在元素上用 `data-anim="fade"`、`data-anim-order="1"` 标记。需要分步展示时加 `data-anim-trigger="click"`。浏览器设置减少动态效果时内容应直接可读。
4. 按[本地流程](codex-local.md)建立工程。以下命令组装网页、生成离线文件并逐页核验，路径均由当前技能和演示工程确定。

```sh
python "<技能目录>/scripts/doctor.py" --html-only
python "<技能目录>/scripts/build.py" export "<项目目录>" --html-only
python "<技能目录>/engine/scripts/verify_deck.py" --html "<项目目录>/web/index.html" --out-dir "<项目目录>/verify" --skip-pptx
```

单文件 HTML 导出可在只有 Python 的环境执行。逐页视觉验收需要浏览器及相应的 Python 依赖，以自检报告为准。

## 交付检查

- 把 `dist/deck.html` 单独放到另一个目录，用浏览器断网打开。确认图片、文字和图表完整，页数和顺序正确。检查桌面与手机视口，小屏整页可见。
- 实测方向键、空格、触屏或界面上一页与下一页。使用了分步显示时，确认先展示当前页内容再翻页。开启系统减少动态效果后再测试一次。带 `?slide=N` 的地址用于截图核验，真正放映时打开裸文件。
- 默认交付可直接放映的 `dist/deck.html`。需要评审时再交付同工程的 `review.html` 和它使用的项目文件。

固定舞台和演讲式布局思路参考 [frontend-slides](https://github.com/zarazhangrui/frontend-slides)，构建与播放由包内的 Oil Slide 脚本完成。
