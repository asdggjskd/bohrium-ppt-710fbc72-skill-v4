# 最小调用示例（合成材料）

本例仅验证接口和渲染链，不是正式案例，也不支持任何真实科研结论。`source.md` 中的全部研究内容和数值均为合成示例。

```bash
python3 examples/make_example.py --out /tmp/ppt-template-example
python3 run.py --case /tmp/ppt-template-example/case.json --out /tmp/ppt-template-output --work /tmp/ppt-template-work --prepare-only
# 按 schema/outline.schema.json 将 outline.draft.json 修订为 outline.json，保留 source_slides 后：
python3 run.py --case /tmp/ppt-template-example/case.json --out /tmp/ppt-template-output --work /tmp/ppt-template-work
```

生成器创建真实 PPTX 母版/多版式模板、含普通图片、图片占位符和原生图表的起始稿及三页合成 PDF。准备阶段输出 `outline.draft.json`、源页定位、起始稿真实预览、模板/版式记录和结构 layout 联系图；完整阶段输出可编辑 PPTX、可见图注、原页—新页映射、证据及运行分解记录。源文件哈希和提取器版本不变时复用缓存。原生图表通过真实源页裁切复用，并明确记录内部数据不可编辑；普通图片直接复用。若本机存在 LibreOffice 或 PowerPoint，则输出 `deck.pdf` 和逐页 PNG，否则标为 `incomplete`，不把结构预览冒充真实渲染。

故障测试：删除 `output_contract` 或将模板路径改为不存在的文件，应得到 `blocked`。把 `outline.draft.json` 原样复制为 `outline.json`，应识别为未审阅草稿并保持 `incomplete`；将 `source_slides` 改为不存在的页码，应产生映射失败。

同输入技术复核和基础 Agent/Skill Agent 对照的记录要求见 `VALIDATION.md`；未获得对照记录时必须报告未知，不得填写估计增益。
