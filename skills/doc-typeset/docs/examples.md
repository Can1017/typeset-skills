# 写作实例与成品预览

[返回使用说明](../README.md) · [备忘录](#决策备忘录) · [讲义与换版](#同稿换版) · [字体与提示块](#字体与提示块选型) · [试卷](#试题与答案分开) · [引文](#带引用的短稿)

下列预览来自本仓库原稿的实际 PDF 页面。点击图片查看大图。命令从 skills/doc-typeset 目录运行，字号与换行会随机器字体有所变化。所有样例仅演示写法和排版。

## 决策备忘录

> 给图书馆值班组写一页建议。我们有四周的晚间座位记录，要决定何时加开一间 24 座自习室。请先给建议，再说明依据、试行期限和复查条件。

[查看原稿](../examples/decision_memo.md)。这份备忘录把观测时刻写清楚，避免拿一次清点推断整个晚上。建议和判断条件是示范性提案，数据为虚构。

```bash
uv run scripts/build_doc.py examples/decision_memo.md -o out/memo
```

<a href="previews/decision_memo.png"><img src="previews/decision_memo.png" width="570" alt="晚间自习室决策备忘录，建议置顶，附五晚座位使用表与复查条件"></a>

## 同稿换版

> 给算法初学者写一页讲义，解释错误的边界更新为什么会死循环。把它按研讨课模板再排一版，保留代码和公式。

[讲义 Markdown](../examples/lesson.md) · [可编辑的 JSON 版式](../examples/seminar.json)

```bash
uv run scripts/build_doc.py examples/lesson.md -o out/lesson
uv run scripts/build_doc.py examples/lesson.md --template examples/seminar.json -o out/seminar
```

| 内置 notes | 研讨课模板 |
|---|---|
| [![蓝色标题的二分查找讲义](previews/lesson.png)](previews/lesson.png) | [![暖棕标题的同一篇讲义](previews/seminar.png)](previews/seminar.png) |

也可以直接用上一步生成的 Word 作为范文。下面的命令只写预览图，便于判断字号、行距和页边距是否合适。若要保留原文件里的校徽与表格，请查看[固定表单用法](../references/template_workflow.md#填写固定-word-表单)。

```bash
uv run scripts/build_doc.py examples/lesson.md --template out/seminar.docx --preview out/from-word.png
```

## 字体与提示块选型

> 同一份课程讲义，想对比不同字体搭配和无框提示块风格，去掉传统左竖线带来的模板感。

在 Markdown 中使用标准 GitHub 提醒语法：

```markdown
> [!TIP]
> **检查每一步是否有进展。** 已经确认 $a[m]$ 太小，就可以排除它。令 $l=m+1$，区间长度 $r-l$ 才会严格减小。
```

通过 `--callout-style`（或在 YAML 中写 `callout_style:`）可以明确覆盖文体默认值。默认按文体选择 `plain`（论文无框直排）、`surface`（讲义浅底）、`lead`（商务结论）：

```bash
# 切换提示块风格：plain（论文）| lead（简报）| surface（讲义）| hanging | rule | frame | leftbar
uv run scripts/build_doc.py examples/lesson.md --format pdf --callout-style hanging -o out/lesson-hanging
uv run scripts/build_doc.py examples/lesson.md --format pdf --callout-style rule -o out/lesson-rule

# 同稿一键横向对比多种字体方案（支持 classic / editorial / modern / book / wenkai）
uv run scripts/build_doc.py examples/lesson.md --compare classic,editorial,book,wenkai --preview out/font-compare.png
```

<a href="previews/callouts.png"><img src="previews/callouts.png" width="760" alt="surface、hanging、rule、frame 四种提示块样式的实际 PDF 渲染效果对比"></a>

若希望保留某个预设的整体结构、仅替换个别部位的字体，可在 YAML 元数据中单项覆盖（自动扫描系统与用户字体目录）：

```yaml
font_pack: editorial
quote_font: LXGW WenKai     # 仅替换提示块与引文字体
body_font: Source Han Serif SC
```

## 试题与答案分开

> 出一份 15 分钟、20 分的数据结构练习，考查二分查找与栈。给出每问分值，参考答案放在第二页。

[查看试卷原稿](../examples/practice_exam.md)。第一页的问题分别是 12 分和 8 分。答案前单独一行写 `<!-- pagebreak -->`，PDF 和 Word 均会显式分页。

```bash
uv run scripts/build_doc.py examples/practice_exam.md -o out/exam
```

| 第 1 页 · 题目 | 第 2 页 · 答案及评分 |
|---|---|
| [![二分查找和栈的题目](previews/practice_exam-1.png)](previews/practice_exam-1.png) | [![查找区间变化表和栈操作评分标准](previews/practice_exam-2.png)](previews/practice_exam-2.png) |

## 带引用的短稿

> 依据所给文献写一段阅读记录。分别说明观察到了什么、哪些原因还不能确定，并列出实际引用的文献。

[查看原稿](../examples/reading_note.md) · [虚构 BibTeX 记录](../examples/sample.bib)。文中使用 `[@sample2025]`，由 Pandoc 解析。不要将示例文献用于真实研究。

```bash
uv run scripts/check_draft.py examples/reading_note.md --bibliography examples/sample.bib --strict
uv run scripts/build_doc.py examples/reading_note.md --bibliography examples/sample.bib -o out/reading
```

<a href="previews/reading_note.png"><img src="previews/reading_note.png" width="520" alt="阅读记录的作者年份引文和参考文献"></a>

**同时使用短文预设、范文和文献库**　下例把同一份稿件按 memo 预设和 JSON 样式排版。若有本地期刊样式文件，可另加 `--csl` 与文件路径。

```bash
uv run scripts/build_doc.py examples/reading_note.md --preset memo --template examples/seminar.json --bibliography examples/sample.bib -o out/brief
```

**换成数字编号**　[示例 CSL](../examples/numeric-demo.csl) 只演示编号和标题，并非期刊投稿样式。检查正文和文末是否都显示 `[1]`。

```bash
uv run scripts/build_doc.py examples/reading_note.md --bibliography examples/sample.bib --csl examples/numeric-demo.csl -o out/numbered
```

## 更长的文档

- [技术方案](../examples/tech_proposal.md)演示指标表、代码和迁移步骤。案例数字仅供演示。
- [学术报告](../examples/academic_report.md)演示封面、摘要、目录、表题脚注与手写编号文献。需按真实材料重新核实每条引文。

## 同一份数据，两种写作任务

[研究短文](../examples/field_study.md)侧重样本和推断边界。[审批简报](../examples/approval.md)先写申请金额，再分列用时、错单、人工三项条件。[运营简报](../examples/brief.md)另用服务台数据演示按业务渠道汇报。以下三张图均由 Microsoft Word 导出。

| 研究短文 | 校刊模板套版 | 审批简报 |
|---|---|---|
| ![默认论文](previews/field_study.png) | ![模板右对齐来源](previews/journal.png) | ![一页审批](previews/approval.png) |

校刊示例将表题左对齐、来源靠右，保留正文两字缩进。可直接使用[保存的校刊版式](../examples/journal.json)重现。

```bash
uv run scripts/build_doc.py examples/field_study.md --template examples/journal.json -o out/journal
uv run scripts/build_doc.py examples/brief.md -o out/monthly
```
