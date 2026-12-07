# 逐页提示词

用定稿封面作为后续页的视觉母图。参考图片按顺序写明各自仅负责的特征，避免把上一页当作新母图。每页保留同一风格 DNA，具体交代镜头、视觉主角、场景、文字安静区、真实素材和该页结论。并列步骤或对比需要逐项点名画面或图表表达，空白区保持安静。

- 先写 `prompts/style.json` 的 `style_dna` 与默认 `ref_roles`。风格覆盖配图媒介、色板、材质、拍法、光影和排字。
- 每页只写 `prompts/sN.json` 的 `scene`、`layout`、`texts`，可附 `shot` 和当页 `ref_roles`。 `texts` 是 `[标签, 逐字稿]` 的数组，数字、单位和必要署名逐条写入。全角竖线 `｜` 改成独立文字项。
- 编译命令把标准小节和 `design-baseline.txt` 的原始字节统一接在每页末尾。成品提示词兼作 `verify_deck.py` 的逐字稿输入。生图时只发送当页 `sN.txt` 与本页实际使用的图。

```sh
python "<技能目录>/engine/scripts/compile_prompt.py" prompts/style.json prompts/s4.json
```

```json
{"shot":"细节特写","scene":"在浅色工作台展示实际仪器接口","layout":"左图右文，右上留作标题","texts":[["标题","先验证时序"],["单位","42 Hz"]]}
```

出图后走查总览中的风格、构图节奏、文字清晰度、外边距、真实标识和视觉主角。只重绘指定失败页，相同输入优先复用已核验成品。需要逐段范例、母图派生以及对照实验时，查[完整提示词规范](../engine/references/prompt-compiler.md)对应章节。
