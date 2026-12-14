# 可编辑原生首稿

## 1. 材料与排版

先定听众决策，把结论、证据与边界放在可互相指认的位置。比较用同轴图，流程/架构用原生图解，预算给算式，访谈留原话与出处；现场页突出变化，阅读版留原数。按语义换行，数字与单位不拆行；标题从 56–76px 起排，优先用[非对称版式与原生图解](diagrams-and-layouts.md)规避等宽三卡、空致谢与装饰英文。构图案例见[审美手册](aesthetic-mastery.md)。

## 2. 准备项目

```text
<deck>/
├── yf-deck.json          # title, ratio:"16:9", canvas:[1920,1080], slides[{title,notes,sources,charts,diagrams,motion_layers}]
├── web/theme.json        # palette(10 套预设), font_style, accent, polarity, bg, motion:"refined"|"cinematic"
├── web/slides/s01.html …
└── assets/media/*.jpg    # 同画风本地高清素材（全幅优先 2560×1440，底线 >=1920×1080，禁外链/水印）
```

`web/slides/s01.html` 首行写页面信息，后面只写内容（引擎自动套 `.slide`，勿重复套层）：

```html
<!-- slide: {"slide_number":1,"bg":"#151311","transition":"morph","transition_dur":820} -->
<div class="cover-stage" style="padding:110px 120px;display:flex;flex-direction:column;justify-content:center;height:100%;">
  <p style="font-size:28px;color:var(--accent-text);">阅览室开放时间讨论</p>
  <h1 data-morph-id="question" style="font-size:104px;line-height:1.08;color:var(--text-primary);margin:20px 0 28px;">晚课结束后，还有多少人在读书？</h1>
  <p style="font-size:36px;color:var(--text-secondary);max-width:1450px;">先看两个阅览室的分时记录，再讨论闭馆时间。</p>
</div>
```

相邻页只给同一主体留 `data-morph-id`（不再叠入场，禁以页码/细线充主体），先缩短路径与尺度差再调时长；省略 `transition_dur` 时原生稿按位移与尺度自动调速。有参考时按[分镜与对照](native-motion.md#从参考到分镜)复核 `quality.motion_review` 与连续换图；常规稿建议 ≤12 MB。

在 `web/theme.json` 设 `"motion":"refined"` 或 `"cinematic"` 开网页联动。按需查[动效选型](motion-layers.md)与[原生翻页库](page-turns.md)；`charts`、`diagrams` 与 `motion_layers` 均可省略 `box`，自动对齐 DOM 槽位（`data-yf-native-chart` / `data-yf-native-diagram` / `data-yf-slot`）。[原生图表与标注](chart-delivery.md)核验读数 `data-yf-value`、计数图 `data-yf-count-source`、过时复查 `data-yf-review-source` 与 `dist/.yf-chart-snapshot.json`；单层线性渐变直出 `<a:gradFill>`、内联 `<svg>` 自动附双轨矢量。

## 3. 构建与验收

首次初始化运行 `python -X utf8 "<skill>/scripts/setup_runtime.py" "<deck>" --mode build`（本机已有 Chrome/Edge 加 `--skip-browser`）；按需用 `scripts/extract_palette.py ref.png --out "<deck>/web/theme.json" --compact` 取色。

```powershell
$py = "<deck>/.yf-ppt-runtime/Scripts/python.exe"
& $py -X utf8 "<skill>/scripts/build.py" first-draft "<deck>"
& $py -X utf8 "<skill>/engine/scripts/verify_deck.py" --html "<deck>/dist/deck.html" --out-dir "<check>" --skip-pptx
```

1. 核对 `dist/deck.first-draft.json` 的 `warnings`、`quality.visible_pair_coverage`、`quality.layout_overlaps`、`chart_integrity` 与 `background_risks`。手改后补跑 `scripts/verify_first_draft.py "<pptx>" --strict-aesthetic --compact`（静态/模板可选 `--delivery-mode static|template`）。
2. 离线打开 `dist/deck.html` 核对图表、图解、工作簿、正文与讲稿；逐页导出 PPTX PNG 跑 `scripts/aesthetic_audit.py "<render_dir>" --compact`，在 PowerPoint/WPS 试播并分清已测与未测范围。
