# 导出与交付核对

`<skill>` 为当前 SKILL.md 所在目录，`<deck>` 为演示项目。新建 PPTX 先按需要运行 `scripts/setup_runtime.py <deck> --mode build`。HTML 可用标准库构建，视觉验收用安装环境的 Python。

## 工程与画幅

`yf-deck.json` 记录标题、页序、备注、来源和图表。 `web/slides/sNN.html` 存分片，`web/theme.json` 存共享主题，`web/index.html` 是组装稿。素材用项目内路径，参考图放 `assets/reference/sN.png`。常规横屏用 16:9，社交图文用 3:4。精确画幅尺寸见[本地格式表](codex-local.md#运行与项目约定)。需要原生图表时同步填[图表数据和像素坐标](codex-local.md#数据图表表格和备注)。

## 构建与质量门禁

```sh
python "<skill>/scripts/build.py" export "<deck>"
python "<skill>/engine/scripts/verify_deck.py" --html web/index.html --pptx dist/deck.pptx --out-dir verify --summary --crops
```

第二条在项目目录运行。只交 HTML 时对构建加 `--html-only`，对核验用 `--skip-pptx` 并省去 `--pptx`。单页更新可加 `--slides N`，先有覆盖其他页的全量结果。结构、画幅或共享主题改动后全量重验。图文版用 `engine/scripts/export_images.py` 输出图片目录与 ZIP。

先读摘要里的阻断项和局部截图，再读 [修复索引](repair.md)。实际查看参考对照、关键字与数据、图表、版式、图和原生对象。完整报告写进 `verify/audit-report.json`。交 PPTX 时分别验证实际渲染和对象可编辑性。渲染依赖、Windows 命令、收据、旧稿回退及局部改稿详见[构建细则](codex-local.md)。
