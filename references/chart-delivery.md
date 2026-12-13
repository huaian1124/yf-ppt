# 同一份数据怎样交付给听众和读者

原生首稿把可编辑图表与内嵌工作簿交给讲者。离线网页让没有听到讲解的人也能找到原数。两者共用 `yf-deck.json`。下面是虚构示例，实际项目请改用核实过的数据。

## 1. 定义图和标注

把下面的对象放到相应页的 `charts` 数组。`box` 按画布像素给左、上、宽、高。ID 在全稿唯一。系列与分类按需要展示的顺序填写，缺测用 `null`，零值用 `0`。

```json
{
  "id": "seats",
  "type": "line",
  "box": [100, 310, 1440, 580],
  "unit": "人",
  "alt": "东厅在座人数逐时下降。数据只有一个晚上。",
  "categories": ["20 时", "21 时", "22 时"],
  "series": [{"name": "东厅", "values": [84, 52, 24]}]
}
```

同页分片只需一个图框。原生导出会在临时页面隐藏该图层，按清单放入可编辑图。最终网页对空图框补入带表头的表格。作者自绘的有效图表保留，需自行确认其数据与视觉呈现。普通分片的素材、结构、转场和备注要求仍按[首稿流程](first-draft.md)执行。

```html
<div data-yf-native-chart="seats"
     style="position:absolute;left:100px;top:310px;width:1440px;height:580px"></div>
<div data-yf-value="seats:0:1-2"
     style="position:absolute;left:100px;top:145px;width:1600px;font-size:64px">
  最后一小时净减 {value} 人
</div>
```

- `seats:0:2` 取第一条系列的第三个值 24。`seats:0:1-2` 计算 52 减 24。下标从 0 开始。引用可以跨页，计算不能跨过缺测。百分比支持常见的 `0%`、`0.0%` 等格式，差值以同一格式显示。若要说“百分点”，请按正确单位单独计算并核对。
- 让标注独占一个纯文本元素，保留一个 `{value}`。只显示数字可用空元素。同页同文的标注用唯一 `data-morph-id` 区分。
- 每个独立元素只声明一种图框或数据来源。`data-yf-count-source="seats:0:2"` 的子项用 `.on`、`data-active="1"` 或 `aria-checked="true"` 标出占用。声明位置从 0 开始。
- 实测零人写 `0`。缺测写 `null`，图示标 `data-yf-state="missing"`。闭馆的数值也留空，在对应系列的 `states` 标 `"closed"`，图示标 `data-yf-state="closed"` 并写明“闭馆”。兼容用 0 占位的旧数据，工作簿留空，表中显示状态。两种情况都不能计算差额。
- 说明单独成框，标 `data-yf-review-source="seats:0:2"`，同文用不同 `data-morph-id`。讲稿跨页可设 `"review_sources":["seats:0:2"]`。保留 `dist/.yf-chart-snapshot.json`。旧快照缺格式，升级后先导出原稿留底。
- 按显示值与单位核对百分比、千分位、负号和小数。重跑保留未处理提醒。多处同数或改写后仍需人工确认。
- 刻意变化的同单位数字标 `data-yf-counter="1"` 或在形状 `descr` 写 `yf-counter=1`。Morph 从 108 元变成 108 人仍会提示。
- 同页图框使用成对 div，保证尺寸和文字对比。独立布局设 `"web_layout":"independent"`，只放宽行内像素坐标比较。复杂 CSS 与 SVG 需看成图。
- 支持 `column`、`stacked_column`、`bar`、`stacked_bar`、`line`、`area`、`doughnut`、`pie`。可按需指定 `font_size`、`color`、`number_format`、`series[].point_colors`、`line_width_pt`、`marker_size`、`legend`、`minimum_scale` 和 `maximum_scale`。饼图或环图用一组值，避免误读。

## 2. 先看原图，再选标签排法

| 图表字段 | 适用时机 | 复核重点 |
| --- | --- | --- |
| `"label_layout":"keep"` | 保留原排法，未指定轴界时默认 | 核对两条分离折线的上下标注以及靠轴的端点 |
| `"label_layout":"split"` | 启用数据标签且指定轴界的双折线默认使用，自动轴也可显式启用 | 交叉时按点分开，同贴一侧时向图内错开。核对零值、同值和首尾，缺测不标。自动轴按数据估算，长数值仍挤则扩大图框或换表。 |
| `"label_layout":"table"` | 三线密集或读者需要精准查数 | 图框中上方看趋势，下方按表头查数。原生表格可编辑。图框太小就扩大或拆页。按需指定 `table_bg` |
| `"data_labels":false` | 只看走势，另有数表或标注 | 保留图例、单位和查数入口。不能与 split 同时使用 |

## 3. 交付前核对

1. 打开 `dist/deck.html`。`verify_deck.py` 检查隐藏、空框和表格越界。仅在复杂背景压字或细线时额外截取底图定位，纯色页不加截图。
2. 看首稿报告。手改后再跑 `verify_first_draft.py`，静态稿或原模板可传 `--delivery-mode static|template`。`quality.chart_integrity` 含单表核验、变更 `value_diffs`、计数图与 `stale_reviews`。`quality.background_risks` 定位不确定底色，`visible_pair_coverage.pairs[].subject_pairs` 列跨页起止、单位。
3. 对照原生图表、工作簿、正文和计数格。公式、多表、外链、特殊引用用原软件复核。手改件留存，确认来源后更新清单并另存。按程序路径区分 PowerPoint 与 WPS，试播、快翻、回退并检查静态输出。
