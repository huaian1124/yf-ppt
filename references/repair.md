# 按问题修复版式

`verify_deck.py --summary --crops` 给出页码、问题代码、修复锚点和可计算的局部截图。边界框用逻辑画布的 `[左, 上, 右, 下]` 表示。完整结果在 `verify/audit-report.json`。仍有阻断项时修对应页再检查，最终看实际交付格式。

## background-mismatch

核对底色、ΔE 和纸纹。比较报告的背景色与同页参考图。复杂环境用该页去字底板及 `bg_image`。

## headline-scale

对照标题框局部图。用骨架中的字号、行数、字重和对照位置恢复参考稿体量，再核对字体回退。常见阻断为标题高度低于参考的 80%，或墨量密度低于 70%。

## extra-text

检查 `prompts/sN.txt` 的逐字清单与分片中的可见文字。只保留用户确认的标题、正文、数据单位和署名。

## expensive-svg-filter

移除高开销的 `feTurbulence`、`feDisplacementMap` 和 `feConvolveMatrix`。需要复杂纹理时使用净板。

## residual-crop-text

按报告指向的素材和边缘缩紧裁切框，或重抽无字透明素材。

## baked-reference-embed

将整页设计参考留在对照预览。切出可用独立素材，单独重建原生文字、表格和图表。

## image-only-slide

检查满版图与可编辑文字是否正确分层。用户需要图片时交图文版。需要可编辑稿时恢复真实文本图层。

## floating-bleed-cutout

检查硬切边是否应贴画布边界。悬空素材可重新提取完整轮廓。

## low-contrast-text

打开标注坐标的文字局部。调整字色、安静区或底片，再测相同字重和字号。

## text-overflows-card

核对容器、换行、内边距和字号。优先给正文留出足够空间，并保留数据单位。

## stage-overflow

检查舞台画幅、固定画布宽高与等比缩放。用窄屏及投影视口复测。

## pptx-missing-image

检查对应的 HTML 图片来源与 PPTX 图像关系。重新编译后从 PowerPoint 或 LibreOffice 读回。

## broken-images

核对项目内素材的路径、MIME、图片能否解码以及是否已嵌入。

## page-errors

查看报告中的脚本错误和资源地址。用断网浏览器重放当前页，验证交付的单文件。

## general

先按完整报告的分组定位。在[引擎还原细则](../engine/references/restore-and-pptx.md)查具体处理和区域。收据只验证当前输入与成品的一致性，最终版式以浏览器和实际 PPTX 渲染为准。
