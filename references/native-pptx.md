# 原生模板和旧稿改写

当用户要求沿用某个 PPTX 的母版、版式或对象，填充模板，或仅修改指定页时，使用 PPT Master 的原生往返流程。整稿重新设计时优先把旧稿当作素材输入，使用主技能的新稿流程。优先沿用用户指定的页数、顺序及需保留的对象。

## 只读结构验收

```sh
python -X utf8 "<技能目录>/scripts/inspect_pptx.py" "改稿.pptx" --baseline "原稿.pptx"
```

这条命令只用 `python-pptx` 并输出 JSON，输入文件可保持关闭。单份文件检查可省略 `--baseline`。每页报告非空原生文字对象、表格、原生图表、含嵌入 XLSX 的图表、图片及讲者备注。`picture_only` 表示可见对象结构只含图片，照片页或海报页可以有意如此。

带原稿时按页码比较画布、页面数和实际文件组成。报告列出改动页以及相关幻灯片、备注、布局、母版、主题、图片或图表工作簿。共享资源改动可能同时影响多页。增删或重排页后用页码与原稿人工对照。报告定位结构差异，版式与字体仍需打开或渲染复核。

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

每一步读取退出状态后再继续。用导出的实际文件验收页数、改写文本和关键对象。检查工具输出的 `passthrough`、`patched`、`rebuilt` 页计数与改动范围。局部修改时比较原稿和成品的[结构报告](#只读结构验收)，检查其他页面以及需要保留的对象。被重建的文字框可能调整字体字段和内边距，渲染改动页和相邻页做目视检查。

引擎不可用或无法满足原稿保留要求时，说明具体卡住的步骤。涉及把原生对象转成位图或重建整份模板时，先让用户选择。

引擎协议与源码见 [PPT Master MIT 许可证](https://github.com/hugohe3/ppt-master/blob/v6.7.2/LICENSE)。
