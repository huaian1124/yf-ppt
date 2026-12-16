# 可编辑原生首稿

## 1. 材料与排版

先定听众决策，让结论、证据与边界可互相指认。比较用同轴图，流程/架构用原生图解，预算给算式，访谈留原话与出处；现场页突出变化，阅读版留原数。按语义换行、数字与单位不拆行；标题 56–76px 起排，优先用[非对称版式与图解](diagrams-and-layouts.md)规避等宽三卡、空致谢与装饰英文。构图见[审美手册](aesthetic-mastery.md)。

## 2. 准备项目

```text
<deck>/
├── yf-deck.json          # title, ratio:"16:9", canvas:[1920,1080], template(可选), slides[{title,notes,sources,charts,diagrams,motion_layers}]
├── web/theme.json        # palette(18套预设), font_style, accent, polarity, bg, motion:"refined"|"cinematic"
├── web/slides/s01.html …
└── assets/media/*.jpg    # 同画风本地高清素材（全幅优先 2560×1440，底线 >=1920×1080，禁外链/水印）
```

`web/slides/s01.html` 首行写页面元数据，其余只写内容（引擎自动套 `.slide`）：

```html
<!-- slide: {"slide_number":1,"bg":"#151311","transition":"morph","transition_dur":820} -->
<div class="cover-stage" style="padding:110px 120px;display:flex;flex-direction:column;justify-content:center;height:100%;">
  <p style="font-size:28px;color:var(--accent-text);">阅览室开放时间讨论</p>
  <h1 data-morph-id="question" style="font-size:104px;line-height:1.08;color:var(--text-primary);margin:20px 0 28px;">晚课结束后，还有多少人在读书？</h1>
  <p style="font-size:36px;color:var(--text-secondary);max-width:1450px;">先看两个阅览室的分时记录，再讨论闭馆时间。</p>
</div>
```

相邻页仅给同一主体留 `data-morph-id`（勿叠入场，禁以页码/细线充主体），先缩路径与尺度差再调速；省 `transition_dur` 自动按几何调速。按[分镜与对照](native-motion.md#从参考到分镜)核 `quality.motion_review`；常规稿 ≤12 MB。

`theme.json` 设 `"motion":"refined"|"cinematic"` 开网页联动；按需查[动效](motion-layers.md)、[翻页](page-turns.md)、[空间运镜](spatial-morph.md)与[v3 进阶](v3-pro-guide.md)。`charts`/`diagrams`/`motion_layers` 可省 `box` 对齐 DOM 槽位（`data-yf-native-chart`/`data-yf-native-diagram`/`data-yf-slot`）；[图表与标注](chart-delivery.md)核 `data-yf-value`/`data-yf-count-source`/`data-yf-review-source` 与快照 diff；单层线性渐变直出 `<a:gradFill>`，内联 `<svg>` 自动双轨嵌入。

## 3. 构建与验收

首次初始化跑 `python -X utf8 "<skill>/scripts/setup_runtime.py" "<deck>" --mode build`（有 Chrome/Edge 加 `--skip-browser`）；取色用 `scripts/extract_palette.py ref.png --out "<deck>/web/theme.json" --compact`（或 `--seed-hex`）。

```powershell
$py = "<deck>/.yf-ppt-runtime/Scripts/python.exe"
& $py -X utf8 "<skill>/scripts/build.py" first-draft "<deck>"
& $py -X utf8 "<skill>/engine/scripts/verify_deck.py" --html "<deck>/dist/deck.html" --out-dir "<check>" --skip-pptx
```

1. 核 `dist/deck.first-draft.json` 的 `warnings`、`visible_pair_coverage`、`layout_overlaps`、`typography_notes`、`deck_rhythm`、`chart_integrity` 与 `background_risks`。手改后补跑 `verify_first_draft.py "<pptx>" --strict-aesthetic --compact`（静态/模板加 `--delivery-mode static|template`）。
2. 离线开 `dist/deck.html` 核图表/图解/讲稿；导 PPTX PNG 跑 `aesthetic_audit.py "<render_dir>" --compact`，实机试播并分清已测与未测范围。
