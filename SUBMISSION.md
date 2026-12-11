# 学术 PPT 模板与格式适配 Skill

## 好任务

科研汇报迁移的难点并非把文字放入新文件，而是同时保持科学内容、母版继承和导出一致性。常见问题包括：新页面未连接目标 layout，正文未进入预期 placeholder；长文本依赖 auto-fit 压缩；图片被拉伸或裁剪掉坐标轴；页脚、页码与标题位置逐页漂移；PDF 中出现字体替换或图片丢失；结论无法回到原论文页码。

本作品处理“科研材料 + 指定 PPTX 模板/起始稿 → 可编辑学术汇报 + 页级证据 + 渲染校验”的完整链路。它不代替 Agent 判断论文主线，也不生成虚构科研图；其确定性部分负责输入契约、OOXML 适配、文本测量、图片缩放、导出和复核。

## 好作品

### 调用方式

```bash
python3 /skills/weekly-skill/run.py --case /input/case.json --out /app/output --work /app/work --prepare-only
# Agent 按 schema/outline.schema.json 将 outline.draft.json 修订为 outline.json
python3 /skills/weekly-skill/run.py --case /input/case.json --out /app/output --work /app/work
```

每次只处理一个案例。准备阶段生成 `outline.draft.json`、源文件哈希与页级文本/原备注、起始稿真实预览、模板与版式记录，以及标明非真实渲染的 `layout-preview.png`；完整阶段生成：

- `deck.pptx`、`deck.pdf`、`rendered/page-XX.png`；
- `outline.json`、`pages.json`、`evidence_map.json`、`source_deck_map.json`；
- `template_audit.json`、`export.json`、`verification.json`、`change_log.json`、`quality_metrics.json`；
- 根部镜像原 `output_contract` 全部字段及 `case_id` 的 `result.json`。

### 关键流程

1. 从案例和 `task.md` 读取文件、受众、时长、语言、精确/上下限页数和小数字号约束；二阶段判定模板与起始稿，歧义输入明确阻断。
2. 解析多母版、layout 全局及局部索引、placeholder idx/type/geometry、主题字体与颜色。生成带“非 PPTX 渲染”标记的结构联系图，供 Agent 在写大纲前检查槽位；写入前形成 layout→placeholder→expected 映射。
3. 从起始稿预填可编辑草稿，Agent 修订问题—方法—结果—限制—结论主线，每页保留逐字引文、原备注和 `source_slides` 原页映射。未修改草稿或无大纲降级均保持 `incomplete`。缓存同时校验源文件 SHA-256、提取器版本及所需资产。
4. 从目标母版新建页面，正文写入实际 placeholder；缺槽位时使用有边界的替代区域并记录。普通图片直接复用，原生图表/表格/组合图形从真实源页按坐标裁切，并记录栅格化限制。图形等比 contain 缩放，可见图注紧跟图片；重大图源遗漏和纯色图片形成警告。
5. 使用真实字体度量、文本框内边距和保守行高估算。字号每次下降 1 pt，最多四档且不低于约束/模板下限；仍溢出时在页数预算内拆为续页，否则标为未完成。
6. 回读保存后的 PPTX，检查 master-layout 图、slide→layout 关系、placeholder 类型、主题签名、实际 run 字号、auto-fit XML 和关键几何 2 px 容差。
7. 优先使用 LibreOffice 导出，Windows 上可尝试 PowerPoint；随后用 Poppler 或 PyMuPDF 生成逐页 PNG，核对页数、文本、容器边界、图片、页面比例、字体嵌入和非空白预览。

### 适用条件与异常处理

运行需要 Python 3.11+、`python-pptx>=1.0,<2`、Pillow>=10,<13 和 PyMuPDF>=1.24,<3；本地测试版本分别为 Python 3.12、1.0.2、12.3.0、2.2。真实 Office 导出需要 LibreOffice，或可用的 Windows PowerPoint；Poppler 可选，缺失时由 PyMuPDF 渲染 PDF。`probe.json` 记录实际库、命令和字体，运行期不调用外部 API。版本及历次评分记录见 `VERSION.json`。

缺少必填字段、任务说明、模板或可读材料时状态为 `blocked`。无 Office 渲染器时保留 PPTX，并生成明确标注的结构预览，真实 PDF/逐页渲染合同字段保持缺失，状态为 `incomplete`。扫描型无文本材料、引文未逐字命中、数字缺少页级证据、图像比例异常或任何必要校验失败均不会被写成 `complete`。无 Agent 大纲或未修改预填草稿时仅保存可恢复的 `incomplete` 产物；无效 `source_slides` 为失败，遗漏原页需复核。措辞相似度、重大图源覆盖和字体嵌入问题以 `warn` 及不确定性记录，不与文件有效性混为一谈。

`examples/` 提供合成材料生成器，可创建真实多版式 PPTX、起始稿和三页 PDF；示例内容不对应正式测试或真实科研结论。

## 好效果

三次正式平台提交的最终得分依次为 **62.3333、58.6667、63.6667/100**（attempt 153546、153754、153903）。参赛者接口未提供逐案例反馈、`probe.json` 或执行日志；本版本不据此虚构失分明细，原始总评、方法变更及包哈希见 `VERSION.json`。

本地合成回归使用一个母版、十一种版式、三页合成论文和含普通图片、图片占位符及原生图表的起始稿：

- 当前原生图表 Agent 主路径由 PowerPoint COM 生成真实 PDF 和 6 页 PNG，57 项检查零失败、零警告，含 7 条逐字证据；原页映射覆盖为 1.0，原文词项覆盖均值为 0.6199。相同修正版的两次缓存运行分别为 6.39 和 44.28 秒，均通过全部检查；后者准备、组装、导出分别约 0.66、0.14、43.27 秒，耗时波动被保留而非只报告最佳值。原生图形的栅格化限制写入不确定性。
- 普通图片直接复用路径为零失败、零警告；同一 PPTX 同时作为模板和起始稿时，原始 1–3 页均保留映射，完整运行约 10.19 秒并返回 `complete`。
- 原样复制预填草稿会识别为 `unedited_draft` 并保持 `incomplete`；可见图注 `Figure 999: 87%` 的独立负例因数字无证据而保持 `incomplete`。未使用原生图形须登记排除理由；遗漏原页、低正文/备注覆盖、无关小 logo 和字体嵌入问题形成可定位警告。

除上述三次平台总分外，其余结果来自明确标注的合成接口测试，不构成对基础 Agent 的量化增益声明。`quality_metrics.json` 只记录当次实测属性，不填估计增益；平台固定对照优先于本地自测。
