# 原生模板和旧稿改写

当用户要求沿用某个 PPTX 的母版、版式或对象，填充模板，或仅修改指定页时，使用 PPT Master 的原生往返流程。整稿重新设计时优先把旧稿当作素材输入，使用主技能的新稿流程。优先沿用用户指定的页数、顺序及需保留的对象。

既有 PPTX 的平滑切换和页内动画改版走[原生 Morph 流程](morph-dynamic.md)，直接用演示包中的原生对象。

## 只读结构验收

```sh
python -X utf8 "<技能目录>/scripts/inspect_pptx.py" "改稿.pptx" --baseline "原稿.pptx"
```

这条命令只用 `python-pptx` 并输出 JSON，输入文件可保持关闭。单份文件检查可省略 `--baseline`。每页报告非空原生文字对象、表格、原生图表、含嵌入 XLSX 的图表、图片及讲者备注。`picture_only` 表示可见对象结构只含图片，照片页或海报页可以有意如此。

带原稿时，`changed_slides` 按相同页码比较幻灯片及其备注、布局、母版、主题、图片和图表工作簿。共享资源改动可能同时影响多页。`added_slides` 列成品新增页码，`removed_slides` 列原稿移除页码，`slide_order_changed` 检查保留下来的页面是否调整了相对顺序。这三个字段按 PowerPoint 内部的幻灯片 ID 判断，适用于从同一原稿保存出的修订版。增删或重排后结合新旧页码阅读报告。

约定只改原稿第 2 和第 5 页时，运行以下命令。只允许所列页面的内容有差异，增删页、重排或画布变化也会使检查未通过。

```sh
python -X utf8 "<技能目录>/scripts/inspect_pptx.py" "改稿.pptx" --baseline "原稿.pptx" --allow-pages 2 5
```

检查通过返回 `0`，超出范围返回 `1`，参数或输入文件有问题返回 `2`。检查未通过时仍输出 JSON，用 `scope_check.unexpected_slides` 和 `comparison` 定位原因。检查通过后打开目标页确认要求的内容确实已更新，再复核版式与字体。

可用 --summary 重点读取对象合计、异常页及范围结论。附 --report verify/structure.json 会保存完整逐页和关联部件明细。两个开关沿用检查结果的退出码。

## 准备引擎

在新项目使用 [一次初始化](install.md#一次初始化) 准备固定版的 PPT Master，或者复用已经装好的官方引擎。将输出的模板引擎路径赋给 `$PptMaster`，运行下列命令时用初始化输出的 Python。该流程使用 PPT Master 的官方发行包并校验其 SHA-256。 [PPT Master v6.7.2](https://github.com/hugohe3/ppt-master/releases/tag/v6.7.2)

```powershell
$yfPython = '<初始化输出的 Python 路径>'
$PptMaster = '<初始化输出的模板引擎路径>'
& $yfPython "$PptMaster/scripts/attribution_guard.py"
```

自行安装时保留原版许可证和完整性检查文件。原生图表编辑需要 `XlsxWriter`，初始化命令会一并安装。

## 导入、编辑和输出

输入为原始 `.pptx` 与改写要求。收到 `.potx` 或旧式 `.ppt` 时，用可用的演示文稿软件另存出一个 `.pptx` 副本，再验证母版、版式及关键对象。输出为新的 `.pptx`。将本地副本、生成物与验收记录放在当前 PPT 项目内。

1. 读取引擎 `workflows/edit-native-pptx.md`。先导入源文稿，然后查看 `authoring-svg-flat/authoring_summary.json` 与导入报告。仅打开要修改的页。需要确认时，聚焦目标页和须保留的要素。
2. 修改对应的 `authoring-svg-flat/slide_NN.svg`。保留修改对象的身份标记，保留继承母版和布局的对象。图表和表格数据使用引擎的原生数据标记，修改时按 `references/native-data-interface.md` 检查并同步确认可视外观。需要时编辑该页备注。只有变更页序、增删页或重复模板页时才写 `page_plan.json`。
3. 刷新页清单、检查文字容量、导出并跑交付检查。以下命令须在相关步骤完成后分别运行。若改了原生表格单元格或图表数据，导出时加 `--native-charts-and-tables`。

```powershell
$Source = '<原稿或模板副本的绝对路径.pptx>'
$Work = '<当前项目的绝对路径>/native-work'
$Output = '<当前项目的绝对路径>/dist/改稿.pptx'
& $yfPython "$PptMaster/scripts/pptx_to_svg.py" $Source -o $Work --inheritance-mode both --roundtrip
# 在此步骤完成指定页修改，再执行下列校验和导出。
& $yfPython "$PptMaster/scripts/svg_authoring_view.py" "$Work/authoring-svg-flat" --refresh-summary
& $yfPython "$PptMaster/scripts/svg_quality_checker.py" $Work --roundtrip --json
& $yfPython "$PptMaster/scripts/svg_to_pptx.py" $Work --roundtrip -o $Output
& $yfPython "$PptMaster/scripts/pptx_delivery_check.py" $Output
```

每一步读取退出状态后再继续。用导出的实际文件验收页数、改写文本和关键对象。检查工具输出的 `passthrough`、`patched`、`rebuilt` 页计数与改动范围。只改指定页时，用[结构报告](#只读结构验收)和 `--allow-pages` 校验范围，检查目标页上需要保留的对象。被重建的文字框可能调整字体字段和内边距，渲染改动页和相邻页做目视检查。

引擎不可用或无法满足原稿保留要求时，说明具体卡住的步骤。涉及把原生对象转成位图或重建整份模板时，先让用户选择。

引擎协议与源码见 [PPT Master MIT 许可证](https://github.com/hugohe3/ppt-master/blob/v6.7.2/LICENSE)。
