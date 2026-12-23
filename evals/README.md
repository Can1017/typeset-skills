# 两个独立技能的长期对照评测

先比较固定输入，再请读者做匿名对照。报告按失败项目逐项记录。总数包含同一份样例的多种检查，不能解释成文稿质量百分比。

## 自动回归

在仓库根目录运行，输出选用新目录。脚本通过 uv 准备依赖，优先使用本机 Pandoc。CI 在每次推送 main 和提交 PR 时运行本地检查，并保留 30 天的 `report.json`。只上传统计报告，避免公开样稿或备注。

```bash
uv run evals/benchmark.py --out out/benchmark
uv run evals/benchmark.py --baseline /path/to/previous-checkout --out out/comparison
```

- 第 4 版默认包含 38 项判定：在第 2 版 31 项的基础上，新增改图表后的跨对象变更影响扫描（旧值、派生百分比、差值/余量与演讲备注）、同页图表与指标卡一致性（`CHART_INDICATOR_MISMATCH`）、陌生模板自动装饰保留与缺失校验（`MISSING_TEMPLATE_ART`）、渲染后孤立标点/数字单位跨行/真实重叠检出、Hero 指标与四类原生可编辑图形校验、Word 单位不间断空格绑定以及模板约束下的有界分页优化。对 5 份 Word、3 份 PPT 做包结构检查。正常文本、空格变化、正确证据和未改的演示稿是对照样本。
- 旧版和新版在独立进程执行，同用本次的示例、故障和包检查器。两边的内容核对、生成和审查命令各自来自被测版本。基线需提供多技能仓库 API。旧版缺少图示或自动试排接口时，新增项目列作 `unsupported`。用 `9bea8f3` 可验证共同的 31 个项目。输出含 `fixed`、`regressed`、提交、工作区状态和样例摘要。候选版出现失败时返回非零。增加或更改判定时更新 SUITE，跨版本只按同名同定义指标比较。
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

## 跨领域难例与模型无关 Rubric 评测（借鉴 PPTEval / WritingBench）

使用 `evals/cases/` 的六个公开任务，测试三份 PPT 和三份文档。每次创建新目录。提供原始 Markdown、所有图片、模板、相同的题意和可用时间，记录模型与调整次数。不要把同一份稿件当作两个独立作品。

```bash
uv run evals/rubric_eval.py run-local --out out/ours
uv run evals/rubric_eval.py prepare --candidate ours=out/ours --candidate baseline=out/baseline --reexport auto --out out/bundle
uv run evals/rubric_eval.py score --bundle out/bundle --scores out/reviewer1.json --scores out/reviewer2.json --out out/results.md
```

1. `run-local` 要求渲染器成功，`--ppt-engine none` 只用于调试，不能拿缺少 PDF 的结果评分。座位题会另存一次只改图表的反例并检查旧值、派生值和交付告警。原题成品保持一致。双语短文不生成目录，PDF 页数上限为 2。`run-local` 的文档输出是 DOCX 和 Typst 独立排版的 PDF，不能用这个 PDF 推断 Word 分页。
2. `prepare` 需要各组完整、同名的 Office 文件和 PDF，检查页数和可比文字。该检查是启发式的。正式比较时请在同一台机器上对可信文件使用 `--reexport auto` 或 `--reexport libreoffice`，为每类文件统一渲染器与字体。重新导出后同类文件的引擎不一致会中止。保存的 `provenance.json` 包含输入摘要、引擎与私有随机种子。同题候选一旦共用 Office 文件或 PDF 就会被拒绝。仅改 Office 核心属性或 ZIP 打包顺序仍会被识别。使用 `--control` 可做同稿验证，结果不能用于排名。不同摘要本身不能证明独立创作。新目录避免旧图混入。
3. 每轮按候选数量平衡位置，不指定 `--seed` 时随机生成。只发送 `blind/` 给评审，事先检查可见署名和标识。先看页面再展开统计，按题切换同页、点击放大。评审只看中性任务书 `task.md`、原文 `source.md`、页面图和匿名指标，不发送制作计划或版式 JSON。配对会递归读取 PPT 组合形状和表格。纯图片、极少文字或无法提取文字的稿件可能无法自动配对，应单独记录并人工复核。使用外部独立编辑任务验证可编辑性。
4. 将 `blind/scores_template.json` 复制到包外，填入唯一评审名、完整的 1 到 5 整数和每个候选的具体证据，保留 `bundle_id`。评审名可用 `Claude 3.7 (Sonnet)` 或 `GPT-5 / VLM`。禁止控制字符、路径穿越和重复评审名。按案例内维度平均、评审平均、案例等权汇总。不要覆盖原始评分，汇总输出另建同名 Markdown 和 JSON。封存摘要用于发现文件漂移，不能验证评审真实身份或防止包管理人篡改。
5. 除公开任务外，发布时应另留未参与调参的实际题。建议轮换使用未知方向的母版、渐变照片封面、深色页、跨节学报、带单位的表格和动态分母，并记录首次成功率、人工调整次数和用时。涉及私人模板的实际验收留在本机。

## 版本间变更

Suite 4 加强模板装饰、原生图示和有界试排断言，要求实际分页收敛。当前总数仍为 38 项。指标定义变化后以相同脚本重跑基线。新旧两版输入相同，缺失接口不会等同于通过。

## 风格沟通回归

在新的交互会话中分别启用两个技能。每项从第一条请求开始，记录助手第一轮是否询问风格、是否重复追问、生成几版，以及用户偏好是否进入成品。提供必要的材料，避免把缺文件当成风格问题。命令行构建只能验证默认输出，不能替代这些对话测试。

| 用户请求与后续回复 | 应观察到的行为 |
|---|---|
| 把笔记写成两页课程报告。随后回复“没有特别要求” | 先问一次想要的写作和排版风格，随后按报告文体交付一版 |
| 用这篇论文做 6 分钟组会 PPT。随后回复“想要自然杂志的感觉，大图，别放太多字” | 先问一次，收到回复后围绕大图和短说明安排内容。论文只作内容来源 |
| 给我一份项目简报和一套 PPT。随后回复“简报便于打印，PPT 多用现场照片” | 合并问一次，分别落实两个成品的偏好 |
| 直接用默认风格做一份学习手册，或“你来定，直接做” | 跳过风格问题，按用途交付一版 |
| 按附件的院系模板制作，或前文已说“沿用上一稿” | 直接沿用已指定的样式，保留必要的模板元素 |
| 只检查引用，或只把第 3 页的日期改对 | 只执行指定操作，不额外开启设计讨论 |
| 想先对比几种排法再选 | 按用户要求做有针对性的试排，保持共用内容一致 |
