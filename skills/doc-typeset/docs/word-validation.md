# 在 Microsoft Word 中验收成品

[回到 README](../README.md) · [模板设置](../references/template_workflow.md) · [自动化测试](testing.md)

以下图片来自 macOS 上的 Microsoft Word 16.118。用 Word 打开仓库样例生成的 DOCX，通过“打印 → PDF”保存到本地，再把指定页导出为 PNG。页数取决于字体、纸张和排版引擎。

## 同一篇讲义，调整前后

| 调整前的第一页，共 2 页 | 调整后的完整讲义，共 1 页 |
|:---:|:---:|
| [![旧版首行缩进影响标题，最后一个例子被挤到下一页](previews/word-before.png)](previews/word-before.png) | [![新版保留最后一个例子，标题居中，代码首行顶格](previews/word-lesson.png)](previews/word-lesson.png) |

[原稿](../examples/lesson.md)的最后一节是“用重复值检验”。第一页看上去很满时，先确认这节还在，再看代码里 `def` 与 `return` 的相对位置。

- **缩进**　旧版同时指定了两字符和 24 磅。Word 把字符缩进带到了标题、代码首行和页码。新版根据正文字号计算首行缩进，12 磅正文仍缩进 24 磅，其他段落可以单独取消。
- **行距**　Word 讲义预设 `notes` 的正文使用最小值 21 磅，一级标题段前 16 磅、段后 7 磅。高公式可撑开行距。模板提供的对应参数优先。
- **打开体验**　这份无目录讲义的标题栏不再显示“兼容性模式”，打开时也没有更新域提示。页码仍是 Word 的 PAGE 域。

## 多页文档

| [课程报告](../examples/academic_report.md)第 4 页 | [随堂练习](../examples/practice_exam.md)第 2 页 |
|:---:|:---:|
| [![正文从页码 1 开始，含独立公式、三线表与两条脚注](previews/word-report.png)](previews/word-report.png) | [![答案另起一页，表格与评分说明在一起](previews/word-answers.png)](previews/word-answers.png) |

报告共 5 页。封面没有页码，摘要与目录依次显示 I 和 II。Word 提示更新目录时，这次对自建样例选择了“只更新页码”。目录中三个条目标为 1、1、2，对应实际第 4、4、5 页。摘要、目录和文献独占一页，自动检查的短页提示可逐页确认。试卷共 2 页，第一页只有题目，第二页有参考答案、五列表格和评分说明。

## 复测与交付

从仓库根目录执行下面的命令。Word 的实测步骤需要在目标机器上另行完成。

```bash
uv run scripts/build_doc.py examples/lesson.md -o out/lesson
uv run scripts/build_doc.py examples/academic_report.md -o out/report
uv run scripts/build_doc.py examples/practice_exam.md -o out/exam
```

1. 用 Word 打开 DOCX 副本。检查首页、节边界和末页。需要更新目录时，先确认文件来源和域内容可信。标题发生增删时更新整个目录并复核格式。
2. 将 Word 打印样张另存为 `out/word-print.pdf`，保留独立生成的 `out/report.pdf`。需要电子版时检查最终交付的那一份。
3. 执行以下命令。第一个检查打印效果，第二个要求电子版至少有一个可解析的文内跳转，否则退出码为 2。

```bash
uv run scripts/inspect_pdf.py out/word-print.pdf --pages all --out-dir out/print
uv run scripts/inspect_pdf.py out/report.pdf --require-internal-links --report out/navigation.json --out-dir out/digital
```

本次 Word 打印件有目录文字和页码，却没有可点击链接。Typst 版有 7 个文内跳转，第 3 页的 `internal_targets` 为 `[4, 4, 5]`。这个数组使用从 1 开始的 PDF 物理页码。外部网址和页面内没有可点击面积的链接不计入 `internal_links`。有文内跳转也可能只有脚注链接，仍需核对目录所在页的目标和条目是否对应。
