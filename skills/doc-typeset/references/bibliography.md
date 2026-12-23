# 参考文献、引文与图表

## 先决定采用哪套规则

| 已有材料 | 做法 |
|---|---|
| 期刊或院系的 CSL 文件 | 用 `--bibliography library.bib --csl journal.csl`。核对样稿中作者顺序、缩写、文献类型、卷期页码和网址 |
| 已核对的本地 BibTeX 或 CSL JSON | 顺序编码用 `--citation-style numeric`，著者年份用 `--citation-style author-date`。省略选项沿用 Pandoc 默认 |
| 手写参考文献 | 保留原始内容，不同时再用文献库生成。逐项核对编号对应关系 |
| Word 范文 | 用 `--inspect-template` 查看 `reference` 和 `reference_heading`，再决定是否需要 `--style-map` |

内置 [numeric.csl](../scripts/numeric.csl) 是通用顺序编码样式，涵盖书、期刊、报告、学位论文、会议论文、网页和数据集等常见类型。它没有覆盖各院校细则和国家标准的全部例外。要求严格遵循某一版本规范时，采用已核准的 CSL 和正式样张。不自动查证文献真伪，不补造访问时间。

## 两种写法

下方的文献库为演示数据。在技能目录运行，保存到不同的输出路径。

```bash
uv run scripts/check_draft.py examples/reading_note.md --bibliography examples/sample.bib
uv run scripts/build_doc.py examples/reading_note.md --bibliography examples/sample.bib --citation-style numeric -o out/numbered
uv run scripts/build_doc.py examples/reading_note.md --bibliography examples/sample.bib --citation-style author-date -o out/by-year
```

使用文献库时按语义分组写入 `[@key]` 或 `[@first; @second]`。CSL 决定标点、排序及作者显示方式。提交前核对转义字符、DOI、数据集版本和网页访问日期。脚注留作注释，不与文末序号混用。

手写条目请在独立段落或标题中写“参考文献”“References”或“Bibliography”。每条单独一行。编号可以连续书写，无需在相邻两条之间再插入空行。下面是虚构的排版测试。

```markdown
正文中的两项观察来自相同的记录 [1, 2]。

## 参考文献

[1] 示例作者. 观察记录的编排[M]. 示例出版社, 2025.
[2] Example A. *A sample field report*[R]. Example Press, 2026.
```

Word 使用原生段落和制表位，正文按编号位数悬挂对齐，普通条目尽量同页，过长段落允许分页。保留引文库生成的超链接、斜体、作者名和编号。默认不强制另起一页，需要时在标题之前单独写 `<!-- pagebreak -->`。Typst 对有编号的条目使用独立编号列，标题后的样式不会影响附录。

## 模板复用与验收

可在版式 JSON 中配置下列角色，数字单位为磅。Word 模板中有多个候选时，使用样式映射指定 `reference` 与 `reference_heading`。过窄的悬挂距离会按编号宽度预留空间。

```json
{
  "reference_heading": {"font": "黑体", "pt": 12, "bold": true, "align": "left"},
  "reference": {"font": "宋体", "latin_font": "Times New Roman", "pt": 10.5, "hanging": 26, "line": 17, "at_least": true, "after": 4, "align": "left"}
}
```

- 先看正文引文是否能定位到文末，再按条目检查来源。不要把图源行的年份或公式编号误当引文。
- 英文长网址可能在不同排版引擎中断到不同行。实际查看两位数编号、长网址及中英文混合书名。重点检查文末孤行、条目内换页、强制两端对齐带来的大空隙。
- Word 把相邻的双语图题、图像和图源尽量保持在一起，表注尽量跟随末行。图源独立成段，避免在正文中断开解释。大图及跨页表格需实际检查。
- 交付前运行 `office_check.py`，用 `--verify-docx` 或 `--verify-pdf` 及相同参数重建比对。导出 PDF 后核对链接及正文可读性。
