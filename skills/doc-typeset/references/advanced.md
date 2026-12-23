# 排版、引用与验收

[返回首页](../README.md) · [范文和固定表单](template_workflow.md) · [Word 样张](../docs/word-validation.md)

命令在技能目录运行。替换输入输出路径即可。只使用任务需要的选项，直接构建时仍沿用原有预设。

## 先比较，再选版

> 同一篇讲义想看经典版、无衬线版和研讨课模板。给我一张对照图，先保留原稿。

```bash
uv run scripts/build_doc.py examples/lesson.md \
  --compare classic,modern,examples/seminar.json --preview out/styles.png
```

[![同一讲义的三版预览](../docs/previews/compare.png)](../docs/previews/compare.png)

- 可混用 2 至 5 个字体方案（`classic`、`editorial`、`modern`、`book`、`wenkai`）、范文路径或 `@模板名`，以英文逗号分隔。模板序号对应命令中的位置。选中后使用 `--font-pack editorial` 或 `--template examples/seminar.json` 构建；提示块样式可另用 `--callout-style surface|hanging|rule|frame|leftbar`（默认按文体选 `plain`（论文）、`surface`（讲义）或 `lead`（简报）；其他可选 `hanging|rule|frame|leftbar`）或 YAML `callout_style:` 调整。YAML 单项字体覆盖中，`body_font`、`heading_font`、`code_font` 同时作用于 Typst 与 Word，`quote_font` 与 `math_font` 仅作用于 Typst。
- 默认比较首页。有封面时可加 `--preview-page 3` 比较物理第 3 页，所有版本都必须有该页。对照图要求新文件名，不输出正式文档。
- 对照图用 Typst 排版。Word 独有样式需另看 Word 预览。原稿自定义字体、系统字体替代都可能让差异变小。

## 识别 Word 细节

> 借用范文的封面、页眉布局、表头和章节编号。署名、单位和标题都用新稿的。

```bash
uv run scripts/build_doc.py examples/academic_report.md --format docx -o out/reference
uv run scripts/build_doc.py examples/lesson.md --template out/reference.docx \
  --deep-template --save-layout out/course.json -o out/styled
uv run scripts/build_doc.py examples/lesson.md --template out/course.json -o out/reused
```

`--template` 保留原来的基础识别。加 `--deep-template` 从 DOCX 或 DOTX 读取额外格式并保存到 JSON 的 `word` 部分，下次直接复用。标题、作者、日期等取自新稿。没有出现在新稿中的信息不会从范文补写。

| 部位 | 识别范围 |
|---|---|
| 封面 | 开头 8 段中常见标题、副标题、Author、Date 样式及分页或分节标记。复用可识别的对齐、字体、颜色和段间距 |
| 页眉页脚 | 末节生效的默认页眉、页脚首段样式及其距纸边的距离。页眉使用新标题，页脚用动态页码 |
| 表格 | 以首表前两行首格为样本，复用文字、对齐、显式底色和 Table Grid 网格。列宽按新内容计算 |
| 编号 | 关联标题的前三级十进制编号，如第 1 章、1.1、1.1.1。目录同步使用识别到的编号形式 |

正文中已有编号时建议加 `--numbering off`。命令行与原稿显式开关优先。封面不完整时可加 `--cover on`。无法识别的复杂母版、主题色、奇偶页差异、文本框、徽标和特殊编号需要人工核对。模板正文、宏和外部关系不导入。Typst 仅使用通用版式参数。需要观察 Word 特有细节时用下方的 Word 导出方式。

## 试排分页

```bash
uv run scripts/build_doc.py examples/lesson.md --balance -o out/balanced
uv run scripts/build_doc.py examples/practice_exam.md --balance --pdf-engine libreoffice -o out/paired
```

对内置版式生成 PDF 时，先检查短页、疑似孤立标题（含页末加粗短小标题）、代码跨页、低分辨率视觉墨迹遮挡和其他页面风险。有提示时 Typst 先依次尝试全局轻度与紧凑版；若文档包含 `<!-- pagebreak -->` 显式分节且仍有非目录短尾页，会进一步仅针对对应短尾分节做局部间距收紧，不牵连其余章节。Word 路径依次尝试轻度和紧凑两种间距，保留验收通过的 DOCX 与对应 PDF。Typst 调整行距、列表/表格内距和标题间距，Word 路径适度收紧段前段后，保留字号、页边距和显式分页。沿用标题跟随、短表聚合及长表跨页规则。

仅当检查评分改善、各类风险次数和总页数没有增加、链接数量没有减少、抽取正文与图片数一致时采用候选版。检查会忽略页眉页脚区域和空白差异。比较图像摘要和大纲。只有完整目录的条目、跳转页和正文页码逐项匹配，才忽略点线后的页码变化。相邻页同列位置的重复表头单独核对内容和次数。摘要、参考文献单独成页可能是合理安排，短页提示需结合原稿判断。试排支持模板，不与多版预览混用。

默认引擎只优化 Typst PDF。选择 `--pdf-engine libreoffice` 或 `--pdf-engine word` 时，从 DOCX 试排，采用的 Word 与 PDF 来自同一版。遇到渲染错误会中止，不覆盖已有正式输出。

### 模板的可调范围

`--target-pages N` 是页数上限，需要配合 `--balance`。超页时默认给出 `TARGET_PAGES_EXCEEDED`，加 `--strict-pages` 会在写入成品前停止。上限不要求将短稿撑满。指定模板时可选 `--balance-scope`。

| 选项 | 可变项 |
|---|---|
| `all`，默认 | 段距、标题间隔、表格上下内距 |
| `paragraphs` | 只调段落及标题间距 |
| `tables` | 只调表格上下内距 |
| `locked` | 禁止收紧，只检查实际页数 |

模板试排不改正文字号、字族、行距规则与页面边距，也不删除强制分页。轻度段距按原间距的 85% 试排，紧凑按 72% 试排。指定目标页数后，Word 可进一步收紧模板未提供的标题默认间距。固定规范优先，无法同时满足时检查分节位置和内容长度。保留本地模板配置与输出版本，重跑请换新路径。

## 用 Microsoft Word 验收

```bash
uv run scripts/build_doc.py examples/academic_report.md --pdf-engine word -o out/native
uv run scripts/inspect_pdf.py out/native.pdf --pages all --report out/native.json --out-dir out/pages
```

仅支持 macOS 上安装在应用程序目录且已完成首次启动的 Microsoft Word。使用本地 Word 脚本接口打开本次生成的独立临时副本，重新分页、更新目录页码、导出并扫描 PDF。不会自动改动 Word 的全局设置，临时刷新结果不会写回正式 DOCX。

macOS 可能要求自动化许可，Word 也可能提示访问本次 `cnprint…` 临时文件夹。核对路径后仅允许本次目录。试排第二份时可能再次提示。权限不足或超时会报错，不会悄悄换引擎。若只要某页图像可改用 `--preview out/page.png --preview-page 4`。

macOS 的 Word 导出默认使用 `~/Library/Caches/doc-typeset/Word`，可用 `CN_DOC_WORD_DIR` 另选专用空目录。脚本核对目录归属和权限（0700），每次预建唯一副本与空 PDF，避免复用旧结果。完成后只清理本次文件。Office 首次使用或系统权限变化时仍可能询问，按需只授予该专用目录。无需全盘访问。并发运行请指定不同的空目录。

可用 `uv run scripts/inspect_pdf.py out/native.pdf --zh-lines --pages all` 提示疑似行首闭标点或行尾开标点。提示包含页码和距页顶的位置。分栏、短表格和 PDF 文字拆分可能导致误报，需看实际页面。

检查公式和目录时同时看实际页面。Word PDF 的下标文字提取可能不准确，目录也可能仅显示页码。交付电子版时用 `inspect_pdf.py --require-internal-links` 检查并复核每项的目标。

## 公式、图表与文献

[完整原稿](../examples/research.md) · [实际 PDF 页面](../docs/previews/research.png)

```bash
uv run scripts/build_doc.py examples/research.md --crossrefs \
  --bibliography examples/sample.bib -o out/research
```

使用 Pandoc 3 的文档结构处理标签。下例中图片路径需换成自己的文件。公式标签单独成段，表题放在表格之前，图标签写在图注开头。各段之间保留空行。

```markdown
计算见{{ref:eq:delta}}，人数见{{ref:tab:counts}}，可选排版效果见{{ref:fig:layout}}。

$$d = n_2 - n_1$$

{{eq:delta}}

{{tab:counts}} 候车人数

| 时段 | 人数 |
|---|---:|
| 早班 | 12 |
| 晚班 | 18 |

![{{fig:layout}} 三种讲义版式](../docs/previews/compare.png)
```

仅编号显式标记的顶层对象，三类各自从 1 开始。标签名用英文字母、数字、短横线或下划线。支持先引用后定义，代码内示例保持原样。重复、缺失或错位的标签会中止构建。DOCX 和 Typst PDF 使用内部跳转。增删对象后从原稿重建编号。Word 内直接移动段落不会自动重排这些编号。文献继续用 `[@key]`、`--bibliography` 和可选的 `--csl`。

## 核对交付文件

使用原稿和相同的构建选项重建临时参照，按需分别执行。不要传 `-o`，待核对文件不会被改写。

```bash
uv run scripts/build_doc.py examples/research.md --crossrefs --bibliography examples/sample.bib --verify-docx out/research.docx
uv run scripts/build_doc.py examples/research.md --crossrefs --bibliography examples/sample.bib --verify-pdf out/research.pdf
```

- DOCX 会先跟踪 Pandoc 转换后的原始段落及单元格，再核对交付文件的正文、文献、数字、公式 XML、链接、图片摘要、表格行数和脚注文字。动态目录页码、页眉和页脚不参与比较。Word 重新保存过的公式可能因 XML 改写被提示复核。
- PDF 核对适用于同环境、同参数的 Typst 版。逐页比较可提取文字、链接、图片和书签大纲。之前加了 `--balance` 时也要带上该开关。字体或引擎不同会影响换行，请勿据此判断内容有误。
- 命令发现差异时返回非零状态，给出首处差异位置。这个检查不能发现原稿中的事实错误、共同的转换错误或所有视觉问题。
