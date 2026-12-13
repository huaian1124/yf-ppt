# 可编辑原生首稿

## 1. 材料与排版

先定听众看完要做的决定。结论、证据和适用范围放在能互相指认的位置。比较用同轴图，预算给算式，访谈留原话与出处。现场页突出变化，阅读版留原数。不凭单次观察推断长期需求。

按语义换行，数字和单位放一起。标题可从 56–76px 试排，正文过多先删重复句、放宽文字区或拆页。配色沿用品牌与材料，换底先挪字再考虑局部遮罩。避免无意义编号、装饰英文、默认等宽卡片和空致谢。需要构图案例再看[审美手册](aesthetic-mastery.md)。

## 2. 准备项目

```text
<deck>/
├── yf-deck.json          # title, ratio:"16:9", canvas:[1920,1080], slides[{title,notes,sources,charts,motion_layers}]
├── web/theme.json        # palette(10 套预设), font_style, accent, polarity, bg, motion:"refined"|"cinematic"
├── web/slides/s01.html …
└── assets/media/*.jpg    # 同画风本地高清素材（全幅背景优先 2560×1440，硬底线 >=1920×1080，禁外链/水印）
```

`web/slides/s01.html` 首行写页面信息，后面只写内容。外层 `.slide` 由引擎生成，再套一层会丢页。

```html
<!-- slide: {"slide_number":1,"bg":"#151311","transition":"morph","transition_dur":820} -->
<div class="cover-stage" style="padding:110px 120px;display:flex;flex-direction:column;justify-content:center;height:100%;">
  <p style="font-size:28px;color:var(--accent-text);">阅览室开放时间讨论</p>
  <h1 data-morph-id="question" style="font-size:104px;line-height:1.08;color:var(--text-primary);margin:20px 0 28px;">晚课结束后，还有多少人在读书？</h1>
  <p style="font-size:36px;color:var(--text-secondary);max-width:1450px;">先看两个阅览室的分时记录，再讨论闭馆时间。</p>
</div>
```

相邻页只给同一对象保留 `data-morph-id`。先写清楚上页视线停在哪儿、下页要看什么，再排一组「展开、细看、停读」。同一张图用原图和裁剪，换作品时由题句或取景框接续，比较时保持基线不动。读长句时尽量只动一处，禁止把页码或装饰细线当主体。联动对象不再叠加入场。原生稿省略 `transition_dur` 可按位移和尺寸变化调速，明写时长优先。常规稿建议控制在 12 MB 内。

有参考时按[分镜与对照](native-motion.md#从参考到分镜)量取主次、留白和停顿。先看 `quality.motion_review.advice` 和 `quality.visible_pair_coverage.pairs[].movement`。对跨屏、骤变、连续三次换图或四次同类同向的动作逐对试播，优先缩短轨迹，说明有意保留的变化。固定画窗可原位叠化，另选题句或圈注联动。

在 `web/theme.json` 设 `"motion":"refined"` 或 `"cinematic"` 启用网页联动，缺省为静态。按需查[动效选型与字段](motion-layers.md)，包括 `motion_layers`、HTML 属性、五类布局和 `smart_finale`。决策页给行动与依据，答辩页回扣关键发现，叙事页以原话或画面收束。保留字段校验，素材不足时用原生文字。120 fps 仅作视频预设或实测目标。

[原生图表与标注](chart-delivery.md)使用清单 `charts` 和同页 `data-yf-native-chart`。空框生成阅读表。正文读数和差值用 `data-yf-value`，座位格用 `data-yf-count-source`，依赖读数的说明用 `data-yf-review-source`。区分零、缺测和闭馆，保留 `dist/.yf-chart-snapshot.json` 与导出回执。

## 3. 构建与验收

已有可用运行时直接构建。首次运行 `python -X utf8 "<skill>/scripts/setup_runtime.py" "<deck>" --mode build`，系统已有 Chrome 或 Edge 可加 `--skip-browser`。按需用 `scripts/extract_palette.py ref.png --out "<deck>/web/theme.json" --compact` 提取参考图配色。

```powershell
$py = "<deck>/.yf-ppt-runtime/Scripts/python.exe"
& $py -X utf8 "<skill>/scripts/build.py" first-draft "<deck>"
& $py -X utf8 "<skill>/engine/scripts/verify_deck.py" --html "<deck>/dist/deck.html" --out-dir "<check>" --skip-pptx
```

1. 首稿已执行严格检查。看 `dist/deck.first-draft.json` 的 `warnings`、`quality.visible_pair_coverage`、`chart_integrity` 和 `background_risks`。手改后另跑 `scripts/verify_first_draft.py "<pptx>" --strict-aesthetic --compact`，静态或模板可选 `--delivery-mode static|template`。
2. 离线打开网页，逐项核对图表、工作簿、正文和讲稿。检查表格、细线、图例、读屏标题和替代说明。复杂底图看实际成图。
3. 逐页导出 PPTX 的 PNG，运行 `scripts/aesthetic_audit.py "<render_dir>" --compact`，核对灰度和原色。按实际应用路径辨别 WPS 与 PowerPoint，试播、快翻、回退并核对静态输出。分别报告已测与未测范围。
