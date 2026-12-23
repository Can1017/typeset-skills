# 怎样验证一次修改

从 `skills/doc-typeset` 或单独下载的 `doc-typeset` 目录执行。测试在临时目录创建输入与成品，不依赖私人文档。安装 Pandoc 和中文字体。验证 LibreOffice 分页时确保 PATH 下有 `soffice`。在安装了 Word 的 Mac 上，可在 `test_advanced.py` 的命令前加 `CN_TEST_WORD=1` 运行本机 Word 验收。

推荐直接使用 `pytest` 一次性收集全部单元测试（`tests/conftest.py` 提供临时目录夹具）：

```bash
uv run --no-project --with pytest --with python-docx --with typst --with pymupdf --with pypdf --with pypdfium2 --with pillow --with defusedxml pytest tests/
```

也可按模块单独运行脚本：

```bash
uv run --with python-docx --with typst --with pymupdf --with pypdf --with pypdfium2 --with pillow python tests/run_smoke_tests.py
uv run --with python-docx --with typst --with pymupdf python tests/test_template.py
uv run --with python-docx --with typst --with pymupdf --with pypdf --with pypdfium2 --with pillow python tests/test_workflows.py
uv run --with python-docx --with typst --with pymupdf python tests/test_writing.py
uv run --with python-docx --with typst --with pymupdf --with pillow python tests/test_advanced.py
uv run --with python-docx --with typst --with pymupdf --with pillow python tests/test_review.py
uv run --with python-docx --with typst --with pymupdf --with pillow python tests/test_release.py
```

| 测试入口 | 模拟情境 | 主要断言 |
|---|---|---|
| [基础构建](../tests/run_smoke_tests.py) | 技术方案、学术报告、长标题、提示框、讲义 | 生成两种格式、保留公式、可点击目录、分页和预览 |
| [版式识别](../tests/test_template.py) | 标题用手动格式、正文用命名样式的 Word 和文本型 PDF | 字号、段前段后、实际基线、参考文字隔离、原件保护 |
| [工作流](../tests/test_workflows.py) | 跨文字片段的表单字段、缺值、预览、重名模板、重复章节、异常页 | JSON 往返、表格与页眉保留、拒绝误覆盖、实际页码、严格模式 |
| [写作场景](../tests/test_writing.py) | 一页短稿、讲义、随堂练习、备忘录、文献库、坏稿、版本化输出名 | 检查提示行号、避免空目录、试题与答案分页、拒绝未解析引用、保护旧输出、文件链接 |
| [高级功能](../tests/test_advanced.py) | 合成范文、错引、数字与公式被改写、试排丢段、多版预览 | 隐私隔离、样式回读、文内跳转、只读核对、拒绝有损分页、保护已存图片 |
| [表格、文体、模板与引用](../tests/test_tables.py) | `test_tables.py`、`test_genres.py`、`test_real_templates.py`、`test_references.py` | 三线表列宽与续表、文体提示块与来源行、双语多节期刊模板、手写编号与 CSL 引文 |
| [发布与边界回归](../tests/test_release.py) | `test_improvements.py`、`test_release.py` | 已有成品保护、有界分页与严格页数上限、只读输入目录与 Mermaid、模板缩进保存、行内代码与脚注/尾注/嵌套表格工程单位保护、TeX 范数上下标 |

[写作与原模板测试](../tests/test_review.py)覆盖本地证据、修订差异、模板图像与奇偶页、非法输入、目录误跳、提示框标签和复用目录清理。

## 在新机器上验收

1. 按 [README](../README.md) 生成两版讲义，核对标题对齐、颜色和代码。运行[实例页](examples.md)中的范文预览。
2. 用 `uv run scripts/inspect_pdf.py out/lesson.pdf --pages all --report out/check.json --out-dir out/pages` 查看每一页。关注缺字、表格越界和题目答案边界。
3. 另用 `uv run scripts/build_doc.py examples/practice_exam.md --pdf-engine libreoffice -o out/word-exam` 检查 DOCX 渲染后的分页。需要承诺特定阅读器表现时，在该阅读器里复核。参见 [Microsoft Word 验收步骤与实测样张](word-validation.md)。
4. 阅读正文并检查实际主张，例如二分查找是否返回重复元素的第一个下标，评分点是否合计 20 分。结构测试不能判定内容正确。

## 更新示例图

修改原稿或渲染规则后，按[实例页](examples.md)重建。用 `uv run scripts/inspect_pdf.py out/lesson.pdf --backend python --pages all --scale 2 --out-dir out/pages` 将成品转为 PNG，核对后按原文件名更新 [previews](previews)。仅提交用于说明的页面截图，不提交测试日志、私人范文或本地模板库。


## 完整性与跨技能回归

在 doc-typeset 目录运行 `uv run tests/test_integrity.py`，覆盖原生修订、批注、拒绝覆盖、表格换列、文样与私有暂存目录。在完整仓库中还可运行[跨版本对照与匿名读者评测](https://github.com/Can1017/typeset-skills/tree/main/evals)。
