---
name: doc-typeset
description: >-
  撰写、修订和排版中文或中英双语报告、方案、讲义、试卷与论文；支持审核作业要求、核对引用与修订差异，
  交付 Markdown、Word、PDF 成品，借用 Word/PDF 范文版式，填写有占位符或空白表格的 DOCX 表单，或给 Word 正文添加原生修订和批注。
  Use for formatted writing and template-based document delivery.
  Skip for ordinary chat rewrites, arbitrary PDF editing or external reference authentication.
---

# doc-typeset · AI 执行手册

> **路径约定**：始终从本 `SKILL.md` 所在目录执行 `uv run scripts/...`；输入/输出文件使用绝对路径并写回用户项目目录；绝不覆盖原始输入或范文。

## 开始前确认风格

1. 新写或重新设计时，先看本次要求、前文已确认的偏好、指定沿用的模板和明确的风格配置。已有风格方向就直接按要求做，以本次说明为准。未指定的细节按文体补齐。只做校对、审查、填表、局部修改或原样转换时沿用原稿，跳过风格提问。
2. **没有风格要求时，动笔前先用一个开放式问题询问用户**，等用户答复后再定风格。仅有题目、文体或内容资料时也要问。可与其他必要问题合并，文档和 PPT 一起做时只问一次，允许两者各有风格。
3. 用户已明确交由你决定、要求直接使用默认风格，或问过后仍无具体偏好，直接交付一版均衡稿，不再追问。按读者和文体选择自然的措辞、清楚的标题层级、适中的留白与少量强调。无人交互的批处理同样使用默认设置。

可结合任务问「这份报告的语气和版面有什么偏好？没有的话，我会写得正式易读，排版留白适中。」只排版时只问版面，保留原文。不要限定选项。只有用户需要比较时才生成多版。

## 分工

模型判断读者需要、措辞、论证、来源真实性和适用边界。脚本只做本地结构、格式和显式一致性检查。不要把摘录匹配当作事实核验，也不要自动把私人稿件送往外部服务。润色时尊重用户指定文样，交付前以陌生读者视角复看结论、条件和下一步。[审阅示例](references/revisions.md)

## 1. 任务路由

| 用户意图 | 执行路径 | 按需读取 |
|---|---|---|
| 新写、扩写或润色文稿 | 结论先行、按读者问题组织，严控修改边界 | [writing_and_style_guide.md](references/writing_and_style_guide.md) |
| 日常文书、作业核对或润色比对 | 用 `review_writing.py --brief / --against` 核查 | [daily_writing.md](references/daily_writing.md) |
| 文献、脚注与引文 | 按院系要求选本地 CSL。通用顺序编码用 `--citation-style numeric`，著者年份制用 `author-date`。只排现有条目时保留原次序和标识 | [文献排版](references/bibliography.md) |
| 直接排版（未提模板） | 按上面的风格确认结果选择预设或自定义参数，模板可选 | 见第 2 节 |
| 撰写、润色或排版中文/双语简历 | 先按内容撰写与去 AI 味规范定稿，再用 `preset: resume` 与 `resume_style`（`classic` / `modern` / `editorial`）配 `--balance --target-pages 1` 控页 | [resume.md](references/resume.md) |
| 审阅或写入 Word 修订痕迹与批注 | 先用 `revise_docx.py --inspect` 读取已有修订与批注锚点；写入时用 `revise_docx.py --author --edits` 另存新稿并回读 | [revisions.md](references/revisions.md) |
| 仿照 Word / PDF 范文版式 | `--template` 提取样式。自定义 Word 样式可配 `--style-map`，需封面、页眉、编号时加 `--deep-template` | [template_workflow.md](references/template_workflow.md) |
| 研究期刊、多节范文或双语模板 | `--inspect-template --deep-template` 预检并保存 JSON。看取样量、说明颜色、摘要和分节，必要时修正 JSON。按唯一段落指定 `--section-start` | [多节与双语](references/template_workflow.md#多节与双语) |
| 空白表单没有占位符 | `fill_docx.py --scan-cells`，按坐标和左侧标签填写，先用 `--cells` 预览。含原文的格子用其他编辑流程 | [空白格](references/template_workflow.md#空白格) |
| 保留原 Word 结构并填 `{{字段}}` | 先列字段再 `fill_docx.py`；插多段正文加 `--body` | [template_workflow.md](references/template_workflow.md#填写固定-word-表单) |

需要把成稿转成汇报时，可选用独立安装的 `ppt-typeset`。首选 Markdown 或 DOCX 原稿，使用其 `scripts/build_slides.py`，检查讲稿中的出处与图表。只需文档交付时无需安装 PPT 技能。

## 2. 默认预设与关键选项

| `preset` | 适用文体 | 默认 `font_pack` | 首行缩进 | 目录 / 配色 |
|---|---|---|---|---|
| `notes` | 讲义、复习笔记、学习手册 | `editorial` | `2em` | 开 / `slate` |
| `academic` | 论文、课程/研究报告 | `classic` | `2em` | 开 / `black` |
| `tech` | 技术方案、架构规范 | `modern` | `2em` | 自动编号 / `slate` |
| `exam` | 闭卷试卷、随堂测验 | `classic` | `2em` | 关 / `black` |
| `memo` | 单页备忘录、速记小抄 | `modern` | `2em` | 关 / `slate` |
| `brief` | 运营简报、项目周报 | `modern` | `0pt` | 关 / 深蓝 |
| `decision` | 审批请求、决策简报 | `modern` | `0pt` | 关 / 深绿 |
| `resume` | 个人简历、求职履历 | `modern` / `editorial` | `0pt` | 关 / `classic`·`modern`·`editorial` |

有指定模板时，先检查正文、标题、表题和来源对应的样式。缺项才使用内置预设。不要擅自复用范文里的署名或正文。来源、表注和图注独立成段，默认不缩进。正文中“来源于……”不按出处处理。

论文、试卷用 `plain` 保留提示的原句，不额外添加标签、边框和底色。写论文时把重要限制放在方法或讨论中。讲义用浅底和简洁文字标签。审批简报首句明确申请事项与金额，验收条件分开列出并注明未达标时的动作。运营简报先写变化与基准，再写原因和下一步。

- **参考文献**。核对正文引文、文末编号、卷期页码和链接。用 `check_draft.py` 查找编号或键缺失。手写编号和文献库二选一。长英文条目检查词距和续行位置，表格及插图的双语题注与出处尽量同页。用户要求的格式优先，未给出的作者、年份、访问日期和 DOI 不补写。
- **字体方案（`--font-pack` / `font_pack`）**：`classic` | `editorial` | `modern` | `book` | `wenkai`；YAML 支持单项覆盖：`body_font`、`heading_font`、`code_font` 同时作用于 Typst PDF 与 Word DOCX，`quote_font`、`math_font` 仅作用于 Typst PDF。
- **提示块（`--callout-style` / `callout_style`）**：按文体使用 `plain`、`lead` 或 `surface`，还可选 `hanging` | `rule` | `frame` | `leftbar`（Typst 与 Word 均差异化实现）；正文使用 `> [!NOTE|TIP|IMPORTANT|WARNING|CAUTION]`。
- **常用标记**：公式 `$...$` / `$$...$$`；强制分页独立一行 `<!-- pagebreak -->`；文献键 `[@key]`；YAML 开关写 `true/false`，CLI 开关写 `on/off`；项目目录可放 `.typeset.yaml`（`doc:` 段）持久化默认 `preset` / `font_pack` / `callout_style`；含 ```` ```mermaid ```` 且本机装有 `mmdc` 时 `build_doc.py` 自动转图嵌入。

```yaml
---
title: 文档标题
subtitle: 副标题（可选）
author: 作者
date: 2026-12-18
preset: notes          # auto | notes | academic | tech | exam | memo | brief | decision | resume
resume_style: modern   # 仅 resume 预设生效：classic | modern | editorial
font_pack: editorial   # auto | classic | editorial | modern | book | wenkai
callout_style: surface # auto | plain | lead | surface | hanging | rule | frame | leftbar
toc: true              # true | false
---
```

## 3. 核心执行闭环（最小示例）

```bash
# 按输出格式验收：体检原稿 → 生成成品（可加 --format pdf / docx）→ 渲染验收（建议加 --sheet 生成缩略图拼图）
uv run scripts/check_draft.py /abs/draft.md
uv run scripts/build_doc.py /abs/draft.md -o /abs/out/result
uv run scripts/office_check.py /abs/out/result.docx
uv run scripts/inspect_pdf.py /abs/out/result.pdf --sheet --zh-lines --report /abs/out/check.json --out-dir /abs/out/previews
```

对修订稿，可在检查时加 `--baseline /abs/previous.pdf`，查看报告中按物理页列出的视觉差异。分页变化会连带影响后续页。宽表要复核长标识符、列间距和续表表头。

高频按需变体（其余高级选项查 [advanced.md](references/advanced.md)）：

```bash
# 学术报告：图表公式联动编号 + 本地 BibTeX 文献库
uv run scripts/build_doc.py /abs/paper.md --crossrefs --bibliography /abs/refs.bib -o /abs/out/paper

# 多版选型对比（只输出对照预览图，不覆盖正式文档）
uv run scripts/build_doc.py /abs/draft.md --compare classic,editorial,wenkai --preview /abs/out/compare.png

# 借用 Word 范文完整样式（不带入旧正文），支持有界分页优化（锁定字体、字号与页边距，仅微调段距与表边距）
uv run scripts/build_doc.py /abs/draft.md --template /abs/ref.docx --deep-template --balance --target-pages 2 -o /abs/out/styled
```

- **数字与单位断行保护**：Typst 与 Word 构建默认对常见“数字 + 短单位/日期”（如 `10 m`、`21.8 s`、`846 MB`、`12 日`）做防跨行保护；`inspect_pdf.py` / `pdf_audit.py` 同步检查孤立中文行首标点与数字单位跨行。

## 4. 按需加载进阶参考

- **多版对比 / `--balance` 试排 / `--pdf-engine word` / `--verify-pdf`** → [references/advanced.md](references/advanced.md)
- **完整场景原稿与成品截图** → [docs/examples.md](docs/examples.md)
- **中文断行、字体、公式与目录链接排错** → [references/typst_cn_pitfalls.md](references/typst_cn_pitfalls.md)

## 5. 交付硬规则

给所有输出使用新路径。已有成品、备份或范文不得覆盖。明确指定页数上限时加 `--balance --target-pages N --strict-pages`。模板只允许调整段距时选 `--balance-scope paragraphs`，只允许表格垂直内距时选 `tables`，全部固定选 `locked`。超页时说明原因，保留原字号、页边距、分节与强制分页。需保证 DOCX 和 PDF 同版时用 Word 或 LibreOffice 导出，复核选中版本、页码、标题和公式位置。默认 Typst 只优化 PDF。

- 只读原稿用 `-o` 指向可写目录，图片按原稿位置解析。缺少 `mmdc` 时核对保留的 Mermaid 源码是否符合交付要求。`--save-layout` 保存提取值，单次 `--indent` 只影响本次成品。
- 工程文稿复核正文、表格、脚注和尾注中的单位、脚注标号和公式上下标。代码与超链接不做单位替换。检查 PDF 时留意 `3.3 V` 后接脚注的情况。

1. **绝不编造**：缺失的数字、引用、人名与表单值严禁补造；只排版已有稿件时保留原文数据与公式，发现疑点单独告知。
2. **必查成品**。Word 运行 `office_check.py`，复核重复样式 ID、失效脚注和尾注引用。交付前运行 `inspect_pdf.py` 并查看实际渲染图（重点核对封面、目录、表图、公式、代码与分页）；含目录电子版加 `--require-internal-links`。
3. **如实报告**：仅对实际运行验证过的引擎与环境声称通过；清楚列出交付路径、关键假设与版式限制。
