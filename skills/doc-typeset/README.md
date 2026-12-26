# doc-typeset

> 本技能隶属于 [typeset-skills](https://github.com/Can1017/typeset-skills) 仓库，可独立下载使用，也可与姊妹技能 [ppt-typeset](https://github.com/Can1017/typeset-skills/tree/main/skills/ppt-typeset) 一同安装。

面向中文与中英双语的写作与排版工具：输入一段需求、Markdown 稿件或参考范文，交付适合打印阅读的 **PDF** 与可编辑 **Word（DOCX）**。既可作为本地 CLI 独立使用，也可安装为 Agent Skill 供 AI 自动撰稿、校对并排版。

| 内置讲义版（`editorial` + `surface` 无框提示块） | 套用研讨课版式（`--template examples/seminar.json`） |
|:---:|:---:|
| [![内置讲义版首页](docs/previews/lesson.png)](docs/previews/lesson.png) | [![研讨课模板首页](docs/previews/seminar.png)](docs/previews/seminar.png) |

---

## 告诉助手你想要的效果

可以直接说「写给跨专业读者，少用术语，每节先讲结论，版面像一本小册子」。只给任务、没有说明风格时，助手会先问一次。回复「你来定」即可按文体得到一份措辞自然、层次清楚的成稿。原样填表或只改错字时保留原格式。直接运行命令不会弹出问题。

## 交付规则

先给新稿一个未占用的名字。输出 DOCX、PDF、PNG 或版式 JSON 中任一目标已存在时，构建会停止。保留手工编辑版，下一轮改用新文件名。环境诊断只检查依赖，实际打开样稿才能确认分页和字体。

有页数上限时，可在 Mac 上按下面的方式让 Word 试排，并在超页时拒绝交付。只需看初稿时可去掉 `--strict-pages`，再检查 `TARGET_PAGES_EXCEEDED`。如果单位要求固定段距和表格内距，使用 `--balance-scope locked`。详见[分页与限制](references/advanced.md#试排分页)。

```bash
uv run scripts/build_doc.py examples/lesson.md --template examples/journal.json --pdf-engine word --balance --target-pages 2 --strict-pages -o out/lesson-reviewed
```

默认 Typst 优化的是 PDF。需要 Word 和 PDF 来自同一次试排时，选 `--pdf-engine word` 或 `--pdf-engine libreoffice`。随包提供 [MIT 授权](LICENSE) 和 [版本号](VERSION)。

### 原稿所在目录只读时

把 `-o` 指向可写目录。Markdown 里的本地图片仍以原稿目录为基准，含空格的路径可以写成 `![示意图](<../图表/主要 结果.svg>)`。本机有 `mmdc` 时会临时渲染 Mermaid，缺少工具或渲染失败时保留代码并提示。

```bash
uv run scripts/build_doc.py /path/to/draft.md --template /path/to/reference.docx \
  --save-layout out/reference.json --indent 0pt -o out/brief
```

这份简报正文不缩进，保存的 JSON 仍保留范文原来的首行缩进。Word 会在正文、嵌套表格、脚注和尾注中保护 `3.3 V`、`12.5 Gbps` 等数字与单位。代码和链接保持原文。复杂公式与长单位仍需查看导出的页面。

## 快速开始

依赖 [uv](https://docs.astral.sh/uv/) 与 [Pandoc](https://pandoc.org/installing.html)（Linux 建议预装 `fonts-noto-cjk` 与 `fonts-stix`；系统或用户字体目录中的霞鹜文楷会自动识别）。

```bash
# 1. 使用 skills CLI 单独拉取安装（推荐，无需克隆整个仓库）
npx skills add Can1017/typeset-skills --skill doc-typeset

# 2. 或克隆完整仓库并安装
git clone https://github.com/Can1017/typeset-skills.git
cd typeset-skills
bash install.sh doc-typeset
cd skills/doc-typeset

# 3. 环境自检并试跑内置示例（在 doc-typeset 目录内运行）
uv run scripts/doctor.py
uv run scripts/build_doc.py examples/lesson.md -o out/lesson
```

> 只需单格式时追加 `--format pdf` 或 `--format docx`；仅做单页试看时改用 `--preview out/page.png`。

---

## 四个核心场景示例

覆盖讲义、论文、试卷与模板填表等日常用法——左侧是给 AI 的自然语言指令，右侧是对应的最小可执行命令。

### 1. 课程讲义与复习笔记（预设 + 字体 + 无框提示块）

- **对 AI 说**：“把这份笔记排成课程讲义 PDF，用典雅书刊字体和无框暖纸提示块，带可点击目录。”
- **YAML 稿件头**（放在 Markdown 顶部，按需删减）：

```yaml
---
title: 《算法分析与设计》核心考点精讲
author: 课程复习整理
date: 2026-12-18
preset: notes           # auto | notes | academic | tech | exam | memo | brief | decision | resume
font_pack: editorial    # auto | classic | editorial | modern | book | wenkai
callout_style: surface  # auto | plain | lead | surface | hanging | rule | frame | leftbar
toc: true
---
```

- **终端命令**：

```bash
uv run scripts/build_doc.py examples/lesson.md --format pdf --font-pack book --callout-style rule -o out/notes
```

### 2. 学术报告与论文（图表交叉引用 + BibTeX 文献）

- **对 AI 说**：“按学术规范排版，自动编号公式和图表，并用本地 `.bib` 文件生成参考文献。”
- **终端命令**：

```bash
uv run scripts/check_draft.py examples/research.md --bibliography examples/sample.bib --strict
uv run scripts/build_doc.py examples/research.md --crossrefs --bibliography examples/sample.bib -o out/paper
```

### 3. 测验试卷与答案分页（显式分页）

- **对 AI 说**：“出一套 20 分随堂练习，纯黑印刷风，参考答案与评分标准另起一页。”
- **写法要点**：在答案标题前单独放一行 `<!-- pagebreak -->`（PDF 与 Word 同步分页）。
- **终端命令**：

```bash
uv run scripts/build_doc.py examples/practice_exam.md -o out/exam
```

### 4. 套用范文版式或填写固定 Word 表单

- **借用范文样式**（支持 `.docx` / `.dotx` / 文本型 `.pdf` / `.json`，不带入范文旧正文）：

```bash
uv run scripts/build_doc.py examples/lesson.md --template ref.docx --deep-template --save-layout @课程模板 -o out/styled
```

- **保留原 Word 校徽与表格，仅填充 `{{字段名}}`**：参见 [固定表单操作指南](references/template_workflow.md#填写固定-word-表单)。

---

### 先看模板识别结果

想沿用期刊样式时，可以说「把正文、双语摘要和表题的识别结果列给我，先试排两页」。给空白表单时，可以说「只填课程名和课时，保留签字栏和合并单元格」。

```bash
uv run scripts/build_doc.py --inspect-template --deep-template --template journal.docx --save-layout out/journal.json
uv run scripts/fill_docx.py form.docx --scan-cells
```

[复用版式、映射分节或填写空白格](references/template_workflow.md#多节与双语)

## 让参考文献有统一的编号列

```bash
uv run scripts/build_doc.py examples/reading_note.md --bibliography examples/sample.bib --citation-style numeric -o out/reading
```

[学术写作与参考文献实例](references/bibliography.md)介绍手写编号、著者年份制、期刊 CSL 和模板样式。文献库负责提供已核准的数据，模板负责字号、缩进和分页。

## 排字选型速览

### 5 套内置字体方案（`--font-pack` / `font_pack`）

| 方案 | 字体组合 | 默认适用场景 |
|---|---|---|
| `classic` | 国标宋体正文 + 黑体标题 | 论文、闭卷试卷（`academic`、`exam` 默认） |
| `editorial` | Charter / 思源宋体 + 思源黑体 + 霞鹜文楷引文 | 讲义、综述、复习全书（`notes` 默认） |
| `modern` | 全思源黑体 + 等宽代码 | 技术方案、单页速记（`tech`、`memo` 默认） |
| `book` | 全衬线宋体 + 霞鹜文楷引文 | 人文报告、书稿式长文 |
| `wenkai` | 霞鹜文楷正文 + 思源黑体标题 | 个人学习手记、轻阅读笔记 |

> 支持在 YAML 中单项覆盖 `body_font`、`heading_font`、`quote_font`、`code_font`、`math_font`，也可用 `--compare classic,editorial,wenkai --preview out/compare.png` 一键横向对比多版首页。

### 按文体区分提示块（`--callout-style` / `callout_style`）

Markdown 使用标准 `> [!NOTE]` / `[!TIP]` / `[!IMPORTANT]` / `[!WARNING]` / `[!CAUTION]`，默认按文体区分。论文与正式研究稿使用无框直排。课堂讲义的 `surface` 使用浅底文字提示。商务简报使用 `lead`，以简短结论句引出正文。

[![四种印刷级提示块样式实渲染对比](docs/previews/callouts.png)](docs/previews/callouts.png)

---

## 文档导航

| 文档 | 内容说明 |
|---|---|
| [AI 执行手册（SKILL.md）](SKILL.md) | Agent 触发条件、决策路由、执行闭环与交付硬规则 |
| [写作实例与样张](docs/examples.md) | 备忘录、讲义、试卷、文献引用的完整原稿与渲染图 |
| [模板与固定表单](references/template_workflow.md) | 从 Word / PDF 范文提取版式、命名模板管理与 `fill_docx.py` 填表 |
| [高级功能与验收](references/advanced.md) | 多版预览、`--balance` 智能分页、Word 原生导出、交叉引用与成品核验 |
| [日常写作与排错](references/daily_writing.md) | 作业要求核对（`review_writing.py`）、润色比对与 [Typst 中文排错表](references/typst_cn_pitfalls.md) |
| [简历排版指南](references/resume.md) | `preset: resume` 三套内置版式、YAML 联系字段、证件照、单页控页与对比预览 |
| [自动化测试](docs/testing.md) | 端到端场景测试说明与完整参数（`uv run scripts/build_doc.py --help`） |


### 表格和改版复核

Typst 输出会按列为长英文词预留宽度，对超过单元格宽度的长词提供换行机会。`--balance` 会在短尾页出现时试排末章或分节，只有内容和跳转校验通过、版面评分提高时才采用候选版。

```sh
uv run scripts/inspect_pdf.py new.pdf --baseline old.pdf --report check.json --out-dir previews --sheet
```

`visual_changes` 列出新增、删除、尺寸变化和像素有差异的物理页。像素范围按 72 dpi 计算，原点在左上角。正常修订也会产生变化，因此视觉差异本身不会触发 `--strict`。三线表的相邻列疑似叠字会触发复核。无框表、跨列合并、数学公式和复杂底图仍应目视确认。

## 从文档制作汇报

另装 [ppt-typeset](https://github.com/Can1017/typeset-skills/tree/main/skills/ppt-typeset) 后，在其目录执行 `uv run scripts/build_slides.py /abs/report.docx --seconds 360 -o /abs/talk.pptx`。也可直接使用 Markdown 原稿。保留讲稿文件以检查原文出处，随后在目标引擎中检查版面。

## 在 Word 里接受、拒绝修改和查看批注

[可运行示例与使用边界](references/revisions.md)包含局部修订、读者视角审阅与指定文样的对比。下图为本机 Microsoft Word 打开示例后导出的审阅标记。

![Word 中的表题修订与批注](docs/previews/word-review.jpg)

生成 DOCX 后可运行 `uv run scripts/office_check.py out/paper.docx`。本地脚本检查结构和显式差异，模型负责事实核验、文献判断、论证与文风。


## 学术论文与商务简报

预设按文体选择无框论文段落、讲义提示与商务结论段。论文不会默认插入带底色的提醒框或提示标签。

```bash
uv run scripts/build_doc.py examples/field_study.md --preset academic --format pdf -o out/study
uv run scripts/build_doc.py examples/approval.md --preset decision -o out/approval
```

论文和简报的样张见[写作实例](docs/examples.md)，模板流程见[模板与表单](references/template_workflow.md)。

## 个人简历（`preset: resume`）

内置 `classic`（经典居中）、`modern`（现代左对齐）、`editorial`（瑞士双栏网格）三套 Typst 简历版式，默认 A4 单页、可点击链接与等宽数字日期，同步输出可编辑 DOCX。完整字段与用法见[简历排版指南](references/resume.md)。

```bash
# 一键横向对比三套版式
uv run scripts/build_doc.py examples/resume_ai_intern.md --preset resume \
  --compare style:classic,style:modern,style:editorial --preview out/resume-compare.png

# 指定瑞士双栏网格样式并严格控页 1 页
uv run scripts/build_doc.py examples/resume_ai_intern.md --preset resume --resume-style editorial \
  --balance --target-pages 1 --strict-pages --format pdf -o out/resume-editorial
```

[![doc-typeset 三套简历版式实渲染对比](docs/previews/resume_compare.png)](docs/previews/resume_compare.png)
