# 本地构建与验收

## 运行与项目约定

`<skill>` 是当前 `SKILL.md` 所在目录，`<deck>` 是当前演示项目目录。优先使用项目自带的 Python 环境并按[安装说明](install.md)确认依赖。引擎会查找本机 Chrome、Edge 和 Playwright Chromium。Windows 的 `pdftoppm.exe` 可能位于 LibreOffice 的 `program` 目录，当次运行可将该目录加入 `PATH`。

```powershell
$yfPython = (Get-Command python).Source
$yfSkill = '<当前 SKILL.md 所在目录的绝对路径>'
$yfDeck = (Get-Location).Path
$env:Path = 'C:/Program Files/LibreOffice/program;' + $env:Path
& $yfPython "$yfSkill/scripts/doctor.py"
& $yfPython "$yfSkill/scripts/build.py" preview $yfDeck
```

- `yf-deck.json` 记录标题、画幅、各页标题及可选的 `notes`、`sources`。页序与 `web/slides/s01.html`、`s02.html` 一致。设计稿存 `assets/reference/s1.png`、`s2.png`，不连续或用其他名字时在对应页声明 `reference`。封面候选是 `covers` 数组，每项有 `label` 和项目内 `image`，`chosen_cover` 是选中的 1 起始序号。
- `web/theme.json` 定义共享主题，`web/slides/sNN.html` 每页一个分片。构建后的 `web/index.html` 是实时预览入口。正式图片引用 `../assets/media/...` 等项目内路径，默认使用 HTML 的 `src` 属性或内联样式的 `url()`，便于单文件 HTML 嵌入。不要在项目中加载远程脚本、字体或样式，链接外部资料用普通超链接。
- `prompts/sN.txt` 保存核对用文案与关键设计提示。`verify/` 保存报告和 `shots/` 中的各页实测截图。`dist/` 存上次导出的文件。`review.html` 可直接打开或在 Codex 展示，重建或核验后刷新即可看到新版本。预览台根据当前源码、素材和 PPTX 的图表与备注确认哪些下载仍有效。提示待重新导出时，用现有项目运行 `build.py export`。要在其他设备上重新构建，带走项目源码和素材。

```json
{
  "title": "校园气象站",
  "ratio": "16:9",
  "canvas": [1920, 1080],
  "slides": [
    {"title": "校园气象站", "notes": "第一段讲稿", "sources": ["原始资料的名称或网址"]},
    {"title": "观测配置", "reference": "assets/reference/s2.png"}
  ],
  "covers": [{"label": "纪实摄影", "image": "assets/reference/s1.png"}],
  "chosen_cover": 1
}
```

常见画布有 `16:9`（1920×1080）、`4:3`（1440×1080）、`3:4`（1080×1440）、`9:16`（1080×1920）、`1:1`（1440×1440）。其他尺寸可用 `宽x高` 像素值。原生图表的 `box` 默认按实际输出画布定位。项目以另外一组像素坐标描述图表时，用 `canvas` 写明该坐标系的宽高。

## 复用已有 PPTX 和图片

完整翻新时提取材料，保留备注、表格、可用原图与来源，图表工作簿必要时从 PPTX 的嵌入关系单独提取。源稿有 SmartArt、嵌入视频、特殊动效或母版时，先决定是在副本上保留和编辑，还是重建对应页。只有照片、器材、外观截图或用户要求保留的素材才从设计稿裁切。量测分辨率先归一到实际画布。

```powershell
& $yfPython "$yfSkill/engine/scripts/extract_pptx.py" '原稿.pptx' --out-dir assets/media --markdown source-slides.md
& $yfPython "$yfSkill/engine/scripts/measure_slide_layout.py" assets/reference/s1.png --json
& $yfPython "$yfSkill/engine/scripts/prepare_plate.py" stitch assets/reference/s1.png assets/reference/s2.png --cols 2 --out assets/design-overview.png
```

图文模式直接运行 `export_images.py --deck <deck> --ratio 3:4`。背景净板、局部透明网格和真实品牌素材分别使用 `brand_ref.py`、`asset_sheet.py`、`crop_asset.py`，读[素材分层规范](../engine/references/restore-and-pptx.md)。生图时遵从当前工具的输入和出图规范。在 Codex 中可用 `image_gen`。保留真实人物照片、版式底稿与模拟数据标识。

## 数据图表、表格和备注

网页表格使用 `<table>`、`<th>` 与 `<td>`，单元格保留真实文字，样式用统一背景和边线。图表先用网页可读元素重建，在外层写 `data-yf-native-chart="temp"`。在对应的 `yf-deck.json` 页记录中加入 `charts` 数组。编译时隐藏网页绘制的图表，生成对应的原生图表和嵌入工作簿。可编辑流程图用简单 CSS 盒与可分选线条，复杂 SVG 视觉对象使用合适的原生形状或独立图片。

```json
{
  "id": "temp",
  "type": "column",
  "title": "早晚气温",
  "box": [80, 330, 1180, 640],
  "categories": ["08:00", "14:00"],
  "series": [{"name": "气温（°C）", "values": [18, 27], "color": "327663", "point_colors": {"1": "DC713A"}}],
  "minimum_scale": 0,
  "maximum_scale": 30,
  "major_unit": 5
}
```

`type` 可取 `column`、`bar` 或 `line`。`box` 是从左上起的 `x, y, width, height` 像素。数据系列数与类别数需一致，`point_colors` 从 0 编号。同一个 ID 只出现一次。数据源缺失时保留原图或说明示例口径。核验时检查 HTML 与 PPTX 的数据、单位、坐标轴和取舍一致，常见偏差可调 `box`、`gap_width`、`font_size` 或网页绘制布局。

## 验收、改稿和故障恢复

常规首稿运行 `build.py first-draft <deck>`，通过后生成 `dist/deck.pptx` 与绑定其 SHA-256 的 `dist/deck.first-draft.json`。明确交静态稿或使用严格模板时按对应流程运行普通导出。验收方法见[可编辑原生首稿](first-draft.md)。

```powershell
& $yfPython "$yfSkill/scripts/build.py" preview $yfDeck
& $yfPython "$yfSkill/engine/scripts/verify_deck.py" --html web/index.html --ref-dir assets/reference --out-dir verify --skip-pptx --summary --crops
& $yfPython "$yfSkill/scripts/build.py" export $yfDeck
& $yfPython "$yfSkill/engine/scripts/verify_deck.py" --html web/index.html --pptx dist/deck.pptx --ref-dir assets/reference --out-dir verify --summary --crops
& $yfPython "$yfSkill/scripts/build.py" preview $yfDeck
```

先读摘要中的页码、局部证据和修复锚点。完整数据在 verify/audit-report.json。终验时再看 `compare-ref-vs-html.png` 和 `compare-html-vs-pptx.png` 的对应区块。特别核对浏览器与 PowerPoint 的中文断行、数据图表的值和字体、表格行高、右边缘、图片轮廓和备注。结构上重开 `.pptx`，核对 `shape.has_chart`、`shape.has_table`、选择可编辑文字和实际页数。自动报告结论与观察冲突时追查原因，注明任何保留的差异。未使用 PPTX 渲染器时说明只做了结构检查。

改指定页时先记录待改页码与需要保留的要素。改 `web/slides/sNN.html` 和相应的 `yf-deck.json` 条目，先用 `verify_deck.py --skip-pptx --slides N` 校验该页。与原版比较其他页的源稿或渲染，确认内容和外观一致后重新导出。需要保留历史交付时先在项目目录创建版本副本。

只交 HTML 时使用 `build.py export <deck> --html-only`，后续刷新预览也传 `--html-only`。缺 Chromium 时先验证系统 Chrome/Edge，再使用上游的 `html_to_pptx.py --from-manifest` 生成原生演示文件。按需调用 `build.py` 中同一个 `add_editable_details()` 补回已声明的备注和图表。该回退须另看 PPTX 渲染，HTML 对照只有浏览能力恢复后才能验证。遇到 PowerPoint 文件被占用时保留这次源稿和历史版，换用新文件名或请用户关闭占用窗口。

## 上游

版式与素材工具来自 MIT 授权的 [Oil Slide](https://github.com/oil-oil/oil-slide/tree/42e50c9b5c32917e3413db98661834875c6aeac1)。`engine/` 里保留其[许可](../engine/LICENSE)和[原始通用流程](../engine/workflow.md)。本地导出继承图片的替代文字，并清理形状默认阴影。预览台参考了上游[插件](https://github.com/oil-oil/oil-slide/tree/42e50c9b5c32917e3413db98661834875c6aeac1/dsh-plugin)的设计稿画廊、播放画布、拉帘和下载操作。
