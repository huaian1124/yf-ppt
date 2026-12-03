# 原生模板和旧稿改写

当用户要求沿用某个 PPTX 的母版、版式或对象，填充模板，或仅修改指定页时，使用 PPT Master 的原生往返流程。整稿重新设计时优先把旧稿当作素材输入，使用主技能的新稿流程。优先沿用用户指定的页数、顺序及需保留的对象。

## 准备引擎

优先使用调用环境中完整安装的官方 PPT Master。在 PowerShell 命令中将实际技能目录赋给 `$PptMaster`。本流程验证过 [v6.7.2](https://github.com/hugohe3/ppt-master/tree/v6.7.2/skills/ppt-master)，提交为 `b113d23720260c411ee47b2b05a73615f954deeb`。未安装时，可以把固定版本放到当前项目的工具目录。Git 克隆目标应为空目录或尚未存在。

```powershell
$repository = Join-Path $PWD 'tools/ppt-master-v6.7.2'
git clone --depth 1 --branch v6.7.2 --filter=blob:none --sparse https://github.com/hugohe3/ppt-master.git $repository
git -C $repository sparse-checkout set skills/ppt-master
git -C $repository rev-parse HEAD
$PptMaster = Join-Path $repository 'skills/ppt-master'
python "$PptMaster/scripts/attribution_guard.py"
```

也可解压[该版本的官方源码 ZIP](https://github.com/hugohe3/ppt-master/archive/refs/tags/v6.7.2.zip)，使用其中的 `skills/ppt-master` 目录。脚本路径以实际获得的位置为准，保留原版许可证和完整性检查文件。用当前项目可用的 Python。检查受影响的引擎依赖，普通编辑使用主技能的 Python 环境，新建或编辑有数据的原生图表时备好 `XlsxWriter`。需要额外功能时查看上游 `requirements.txt` 的对应部分。

## 导入、编辑和输出

输入为原始 `.pptx` 与改写要求。收到 `.potx` 或旧式 `.ppt` 时，用可用的演示文稿软件另存出一个 `.pptx` 副本，再验证母版、版式及关键对象。输出为新的 `.pptx`。将本地副本、生成物与验收记录放在当前 PPT 项目内。

1. 读取引擎 `workflows/edit-native-pptx.md`。先导入源文稿，然后查看 `authoring-svg-flat/authoring_summary.json` 与导入报告。仅打开要修改的页。需要确认时，聚焦目标页和须保留的要素。
2. 修改对应的 `authoring-svg-flat/slide_NN.svg`。保留修改对象的身份标记，保留继承母版和布局的对象。图表和表格数据使用引擎的原生数据标记，修改时按 `references/native-data-interface.md` 检查并同步确认可视外观。需要时编辑该页备注。只有变更页序、增删页或重复模板页时才写 `page_plan.json`。
3. 刷新页清单、检查文字容量、导出并跑交付检查。以下命令须在相关步骤完成后分别运行。若改了原生表格单元格或图表数据，导出时加 `--native-charts-and-tables`。

```powershell
$Source = '<原稿或模板副本的绝对路径.pptx>'
$Work = '<当前项目的绝对路径>/native-work'
$Output = '<当前项目的绝对路径>/dist/改稿.pptx'
python "$PptMaster/scripts/pptx_to_svg.py" $Source -o $Work --inheritance-mode both --roundtrip
# 在此步骤完成指定页修改，再执行下列校验和导出。
python "$PptMaster/scripts/svg_authoring_view.py" "$Work/authoring-svg-flat" --refresh-summary
python "$PptMaster/scripts/svg_quality_checker.py" $Work --roundtrip --json
python "$PptMaster/scripts/svg_to_pptx.py" $Work --roundtrip -o $Output
python "$PptMaster/scripts/pptx_delivery_check.py" $Output
```

每一步读取退出状态后再继续。用导出的实际文件验收页数、改写文本和关键对象。检查工具输出的 `passthrough`、`patched`、`rebuilt` 页计数与改动范围。局部修改时，可在原稿和成品 ZIP 内对比其它幻灯片的 XML，以及要求保留的图表、嵌入数据、母版、版式和备注。渲染改动页和相邻页做目视检查。导入报告中的样式提示可能来自编辑预览，验收以输出文件的实际对象和渲染为准。

引擎不可用或无法满足原稿保留要求时，说明具体卡住的步骤。涉及把原生对象转成位图或重建整份模板时，先让用户选择。

引擎协议与源码见 [PPT Master MIT 许可证](https://github.com/hugohe3/ppt-master/blob/v6.7.2/LICENSE)。
