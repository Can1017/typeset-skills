# 两个独立技能的长期对照评测

先比较固定输入，再请读者做匿名对照。报告按失败项目逐项记录。总数包含同一份样例的多种检查，不能解释成文稿质量百分比。

## 自动回归

在仓库根目录运行，输出选用新目录。脚本通过 uv 准备依赖，优先使用本机 Pandoc。CI 在每次推送 main 和提交 PR 时运行本地检查，并保留 30 天的 `report.json`。只上传统计报告，避免公开样稿或备注。

```bash
uv run evals/benchmark.py --out out/benchmark
uv run evals/benchmark.py --baseline /path/to/previous-checkout --out out/comparison
```

- 第 2 版默认包含 31 项判定，加入了零行距、双图同页、续页复用、小图和连续重复图检查。对 5 份 Word、3 份 PPT 做包结构检查。还检查数值与单位、主体互换、否定词、证据定位、表格换列、隐藏的工作簿断链、图表读数、越界、限制条件和文稿转换。正常文本、空格变化、正确证据和未改的演示稿是对照样本。
- 旧版和新版在独立进程执行，同用本次的示例、故障和包检查器。两边的内容核对、生成和审查命令各自来自被测版本。基线需提供多技能仓库 API，例如 `fd61856`。输出含 `fixed`、`regressed`、提交、工作区状态和样例摘要。候选版出现失败时返回非零。增加或更改判定时更新 SUITE，跨版本只按同名同定义指标比较。
- 可选 `--external /path/to/anthropics-skills` 额外对 8 份文件执行外部结构校验。只传入可信的本地检出，命令会执行其中的 Python 代码。验证过的参考版本为 [Anthropic c82f95b](https://github.com/anthropics/skills/tree/c82f95bc9d46711013adb11f692bcd915f559ce0)。不会自动下载或将外部工具随技能发布。
- 包检查不会判断文字是否清楚、论证是否成立或引用是否可信。导出同一页后检查实际版面，使用相同引擎和字体。Word 和 PowerPoint 的本机验证留在发布前，CI 使用 LibreOffice 做跨环境测试。

## 读者匿名对照

选定材料、受众和时间，给每个参评技能同样的原文、提示、模型、修改次数和导出引擎。每组文件放入单独目录，各目录顶层的 PDF 文件名集合应相同。可一并加入其他公开技能产出的 PDF，若仅能提供静态页面，另评可编辑性。每种设置建议独立生成三次并分别保存。重复洗牌不会产生新的生成样本。

```bash
uv run evals/blind.py runs/old runs/new runs/other --out out/readers
uv run evals/blind.py --out out/readers --score
```

第一条命令随机排列每个样例的版本，逐页导出 PNG，生成 `reader/ratings.csv` 与单独的 `key.json`。可用 `--seed` 固定排列，`--trials` 只用于重复安排读者轮次。发给评审者的材料仅包含 reader 目录与题目。页面上的署名、页脚和水印仍可见，交付评审前自行检查。签名、内嵌图表能否修改等问题由另一个人打开源文件测试。

每行填写正确回答数、总题数、版面评分（1 无法使用，3 需要局部调整，5 可直接使用）、手工修改次数和耗时分钟数，可附评语。预先约定题目答案和可接受的改写。第二条命令按版本汇总回答正确率及评分、次数和用时中位数。没有真实评分时保留空表，不得填入推测值。

| 任务 | 常规样本 | 困难样本 | 读者应能回答 |
|---|---|---|---|
| 讲义 | 二分查找讲义 | 试卷与答案分区 | 区间为何缩短，目标不存在怎么办 |
| 技术评审 | 技术方案 | 增加多页宽表和混合单位 | 指标变化多少，有哪些前提，何时回退 |
| 学术答辩 | 候车记录报告 | 同页含公式、图表和反例 | 差值是多少，能否推断客流变化 |
| 日常汇报 | 图书馆座位 | 观察结论后才出现适用范围 | 在哪几天试行，怎样决定继续 |

评测只记录版本间的可复现差异。正式保存结果时附上所用提示、引擎、模板来源与匿名化说明，保留失败样例和正常对照。原稿、备份、来源清单及私人审阅意见不提交到公开仓库。

## 版式与审美复核

匿名评分表新增五个可选字段。按 1 至 5 分分别记录视觉层次、留白、对比度、阅读顺序、文体匹配度。汇总展示各项中位数与有效回答数。留空表示未评价，旧版评分表仍能读取。建议先让读者在五秒内指出关键结论，再问他们依据在哪里、能否看清图例和来源。先记录实际体验，再查看自动检测提示。

跨文体可用 [审批](../skills/doc-typeset/examples/approval.md)、[论文](../skills/doc-typeset/examples/field_study.md)、[商务月报](../skills/doc-typeset/examples/brief.md) 和 [演讲](../skills/ppt-typeset/examples/decision.md) 四份样例。验收外部模板时，另检查自定义样式、母版的旧文字、图文框裁切和原文件是否保持原样。

## 开发者技能对照

[固定版本](community.json)记录两位个人开发者的实现。Word 选择 [Gostyan 的 docx-editor-cn](https://github.com/Gostyan/docx-skill-4-cn-paper)，测试中文表格、公式、范文编辑。PPT 选择 [Hugo He 的 ppt-master](https://github.com/hugohe3/ppt-master)，测试原生模板往返编辑、示例页复用、原生图表和备注。另保留 Anthropic 的同题组。星数用于选样，不参与评分。每次升级对照版本需核实来源和路径，保留独立的结果目录。

为每个工作流独立准备同名 DOCX 或 PPTX 和原生应用导出的同名 PDF。记录模型、人工修整、模板预处理及额外脚本。使用相同提示、素材和目标页数，下一组只沿用共用输入。若共用文案或讲稿，报告需标明只比较排版。不要把资料上传给公开项目。

```bash
uv run evals/compare_office.py runs/local runs/community runs/anthropic \
  --brief prompts.md --inputs school.pptx form.docx data.csv photo.jpg \
  --engine "Word and PowerPoint for macOS" \
  --word /path/to/docx-skill-4-cn-paper --slides /path/to/ppt-master \
  --out out/attempt1/results.json
uv run evals/blind.py runs/local runs/community runs/anthropic --out out/attempt1/blind
```

两个检出目录参数可省略。提供时会验证指定的 Git 提交、已跟踪文件状态并记录关键文件摘要，整个测量过程不执行第三方代码。结果包含材料摘要、文档节数、公式和表格数、各页原生图表、位图框面积占比、讲稿存在性和建议秒数。表格不统计嵌套对象，图片统计包含页内校标，不能直接当作证据图数量。使用已导出的可见页演示稿。报告无法证明每条流程实际使用了相同输入，须配合制作记录、计时和读者评价。只将脱敏后的通用夹具放入 CI。
