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
- **计数图核对与三态区分（v2.15）**：手绘或自排的计数点阵/座位格可在容器标注 `data-yf-count-source="seats:0:2"`，导出时自动核对激活项（`.on` / `data-active="1"` / `aria-checked="true"`）数量与清单值是否一致；并用 `data-yf-state="missing"|"closed"` 及清单 `states` 严格区分 **零值 `0`、缺测 `null` 与闭馆/停用**，禁止把缺测或闭馆画成普通 0 格空厅。
- **改数联动过时复查（v2.15）**：在依赖某读数的比例句或解读句上标注 `data-yf-review-source="seats:0:2"`（如「100 个座位，约四分之一还坐着人」）；每次构建保存 `dist/.yf-chart-snapshot.json` 读数快照，下次改数时若原句或关联讲稿未同步修订，输出 `value_diffs` 与 `stale_reviews` 复查清单。**未声明语义的原文（如「24 小时自助还书」、日期、页码、受访者引语）绝不自动改写或误报。**
- **跨页计数器声明**：若同名 Morph 数值刻意随页更新读数（且单位一致），可标 `data-yf-counter="1"`（或形状 `descr` 含 `yf-counter=1`），核验器将区分为有意计数器；若同名对象单位突变（如「108 元 → 108 人」），即使同名也会提醒核对。
- 网页图框需对应同一页。独立布局有意采用不同尺寸时，在图表对象写 `"web_layout":"independent"`。它只放宽行内像素坐标比较。复杂 CSS 与 SVG 依赖实际渲染。空框请用成对的 div 标签，给出足够的宽高和可读文字色。
- 支持 `column`、`stacked_column`、`bar`、`stacked_bar`、`line`、`area`、`doughnut`、`pie`。可按需指定 `font_size`、`color`、`number_format`、`series[].point_colors`、`line_width_pt`、`marker_size`、`legend`、`minimum_scale` 和 `maximum_scale`。饼图或环图用一组值，避免误读。

## 2. 先看原图，再选标签排法

| 图表字段 | 适用时机 | 复核重点 |
| --- | --- | --- |
| `"label_layout":"keep"` | 默认，原图已经清楚 | 核对两条分离折线的上下标注以及靠轴的端点 |
| `"label_layout":"split"` | 发现双折线交叉或数值接近 | 按时点分开。指定上下轴界可估计贴边空间。两线同时贴边时保留原排法，实际成图仍挤则换表 |
| `"label_layout":"table"` | 三线密集或读者需要精准查数 | 图框中上方看趋势，下方按表头查数。原生表格可编辑。图框太小就扩大或拆页。按需指定 `table_bg` |
| `"data_labels":false` | 只看走势，另有数表或标注 | 保留图例、单位和查数入口。不能与 split 同时使用 |

## 3. 交付前核对

1. 打开最终的 `dist/deck.html`，看真实图框。`verify_deck.py` 检查隐藏、空框与表格越界；仅当检测到文本或细线压在照片、渐变、斜纹或透明层上时，按需额外截取背景图定位局部低对比区域与建议调整方向（纯色页零额外渲染；无法还原真实底色时不编造分数）。
2. 运行 `verify_first_draft.py`（静态稿或原模板可传 `--delivery-mode static|template`）。`quality.chart_integrity` 记录静态单表核验、快照 `value_diffs`、计数图核对与 `stale_reviews`；`quality.background_risks` 与 `visible_pair_coverage.pairs[].subject_pairs` 分别列出复杂底板区域定位与跨页起点/终点/单位语义对照。公式、多表、外链与特殊引用仍留为待核。
3. 逐页核对原生图表、工作簿、正文引用、计数图和单位。发现手改先保留手改件，确认哪一份为准后更新清单再另存。最终在真实目标客户端（按可执行路径区分 Microsoft PowerPoint 与 WPS `wpp.exe`）检查原生预览、快翻、回退与静态输出。
