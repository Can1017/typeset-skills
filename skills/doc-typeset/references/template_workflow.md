# 选择版式和填写表单

以下命令从本技能目录运行，输入输出可以使用绝对路径。使用默认版式时跳过这里的步骤。附件可能只是资料来源，仅在用户要求匹配版式时将其传给 `--template`。

需要参照封面、页眉页脚、表格和多级编号时，见[深度 Word 格式识别](advanced.md#识别-word-细节)。

## 从范文提取格式

```bash
uv run scripts/build_doc.py draft.md \
  --template 范文.docx --save-layout @课程 --preview preview.png
uv run scripts/build_doc.py --list-templates
uv run scripts/build_doc.py draft.md --template @课程 -o result
```

- `--save-layout` 保存的是识别到的范文属性。例如范文正文缩进 22 磅，构建时另传 `--indent 0pt`，新稿将不缩进，已保存的版式仍为 22 磅。
- 指定 `--template` 即可直接导出。保存和预览均可选，仅在用户需要复用时保存到版式库。预览会临时排完整稿，只输出第 1 页 PNG。控制台给出识别结果和采样数量。
- DOCX 和 DOTX 提取末节的纸张、四边页边距、常见命名样式和手工设置。优先采样叙述段，识别前几段居中的主标题，并按文字标签、段落样式及大纲级别分开统计。彩色编辑说明可能干扰取样，查看 notes 和 samples。核对标题、字体和缩进是否匹配。若不匹配，保存到任务目录的 JSON，修改并用 `--template 修改后.json` 再试。
- 文本型 PDF 的识别由 PyMuPDF 完成。通过前八页估计正文和标题字体、字号、颜色和粗细，读取首页纸张。印刷或扫描图像无法可靠提供这些信息。遇到扫描件或旧版 DOC 时优先找可编辑原件。
- 仅提取格式。原文、外部关系、页眉文字、签名和校徽不会复制。表格、提示框与独立封面使用内置布局。已识别属性优先，缺项回退预设。Word 与 Typst 的字体替代、行距及分页可能不同。需要跟随 Word 分页时在 Mac 上用 `--pdf-engine word`，跨平台可用 `--pdf-engine libreoffice`，详见主说明。
- `@名称` 默认对应 `~/.config/cn-doc-typeset/templates/名称.json`，可设置环境变量 `CN_DOC_TEMPLATE_DIR`。保存不覆盖已有文件。JSON 也可以独立于版式库分享，检查字体授权与机器可用性。

下面是一份可直接使用的最小配置。页面以毫米计，字号与首行缩进以磅计。颜色为六位十六进制。角色有 title、subtitle、body、h1、h2、h3、caption、figure_caption、source_note。可设置 font、latin_font、pt、bold、color。段前与段后用 before、after 表示，单位为磅。Word 还可设置 align、indent 与 line。提取 Word 范文时，行距数值和规则作为一组选择。Typst 按磅值或字号估算正文基线间距。

| Word 行距 | JSON 中的正文设置 |
|---|---|
| 最小值 21 磅，允许高公式撑开 | `{"line": 21, "at_least": true}` |
| 固定值 22 磅 | `{"line": 22, "exact": true}` |
| 1.5 倍 | `{"line": 1.5}` |

将上述设置放在 `body` 下。`exact` 和 `at_least` 不能同时为 true。旧配置中的固定值仍然有效。旧版从最小值范文保存的配置需要重新提取或手动改为最小值。

```json
{
  "version": 1,
  "page": {"left": 30, "right": 25, "top": 26, "bottom": 26},
  "title": {"pt": 20, "bold": true, "align": "center"},
  "body": {"pt": 12, "line": 22, "exact": true, "indent": 24},
  "h1": {"color": "143C58", "pt": 16}
}
```

## 填写固定 Word 表单

只在用户要保留现有 DOCX 内容和结构时使用。先查看模板与占位符。支持正文、表格、页眉页脚、脚注及尾注内的单行 `{{字段名}}`，可跨同一段落里的多个文字片段。新文字沿用占位符起始位置的格式。未指定的数据不能凭空补齐。

```bash
uv run scripts/fill_docx.py 申请表.docx
uv run scripts/fill_docx.py 申请表.docx --data fields.json -o 已填写.docx
```

例如表单写有 `{{课程}}` 和 `{{学期}}` 时，可使用 `{"课程":"算法分析与设计","学期":"秋季"}`。缺失字段、额外字段、跨行占位符和已存在的输出路径都会被拒绝。仅用于可信的无宏表单，不执行模板指令。模板其余内容保留，包括旧文字、作者、批注和外部链接，交付前需检查。任意 Markdown 和空白区域不能用占位符模式填写。无字段的普通表格用下方的坐标模式。

## 保留原 Word 模板并插入正文

当校方要求保留真实徽标、文本框、页眉页脚或原生编号时，选用可信的空白 DOCX 模板。在主文档普通段落单独写 `{{正文}}`，其他单行字段仍使用双花括号。可在 Word 中给正文占位段设置段落样式。勿把占位段放在文本框、表格、列表或带书签的段落中。

```bash
uv run scripts/fill_docx.py 课程报告模板.docx
uv run scripts/fill_docx.py 课程报告模板.docx --data examples/master-data.json --body examples/master-body.md -o 报告.docx
```

[正文片段](../examples/master-body.md) · [字段示例](../examples/master-data.json) · [Word 实测样张](../docs/previews/master.png)

只有正文时可省略 `--data`。正文不带 YAML。支持普通段落、加粗与斜体、模板中已有对应样式的标题、简单表格和可编辑公式。表格自动宽度按版心展开。保持模板已有的图像、分节和编号定义，生成标题使用模板标题样式，不能推断手写编号规则。新正文的图片、链接、列表、代码块、脚注和文献键等暂不支持。遇到这类输入会停止，可改用普通构建和 `--deep-template`。

此路径会保留模板原有文字、批注、属性和外部关系。只使用可信空白模板。提交前确认原有姓名、批注、旧目录和文本框溢出情况。只想借用版式或拿到别人的范文时，用 `--template` 提取格式。

## Word 模板角色映射

Word 中的自定义一级至三级大纲级别可以自动识别。模板用了自定义名称或有多个候选样式时，把需要覆盖的角色写入 JSON。只需列出需要指定的项。用样式名或样式 ID 均可，匹配不到、重名或重复占用同一样式时停止。

```json
{"title":"校刊主标题","body":"校刊正文","h1":"篇内标题","caption":"表格说明","source_note":"材料出处"}
```

```bash
uv run scripts/build_doc.py examples/field_study.md --template 校刊模板.docx --style-map roles.json --save-layout out/journal.json -o out/article
uv run scripts/build_doc.py examples/field_study.md --template out/journal.json -o out/reuse
```

正文、表题、图题与来源可分别指定。中文与西文字体分别使用 `font` 和 `latin_font`，按字符设置的首行缩进换算成磅。`--indent` 显式覆盖模板正文缩进。来源行默认左对齐、缩进为零，指定来源样式时按模板执行。文本 PDF 只能估计部分样式与对齐，需复核。页眉、封面和表格细节仍需 `--deep-template`，保留原版标志和签章区域请用可信的空白表单与 `fill_docx.py`。

论文和考试预设中，提醒标记转换为正文，不会生成装饰性标签或框。讲义和教程保留浅底文字标签。显式指定 `--callout-style` 时以此为准。若标记本身承担安全警示含义，应在原句中写出警告或选择保留标签。

## 多节与双语

先只看提取结果。保存的 JSON 可本地修正或交给另一位作者复用。它包含格式参数和取样统计，不复制签名、示例文字或页眉内容。不要把包含私人名称的样式映射或表单值发到公开仓库。

```bash
uv run scripts/build_doc.py --inspect-template --template journal.docx --deep-template --save-layout out/journal.json
uv run scripts/build_doc.py paper.md --template out/journal.json --deep-template --format docx --section-start "1　数据与方法" -o out/paper
uv run scripts/office_check.py out/paper.docx
```

- 读 `samples` 和 `notes`。Word 的零行距不作为显式行距。对格式说明、参考文献、标题和正文分开取样。若主色本身是亮色，请用 `--style-map` 明确指定正文。手写 JSON 的行距仍须有效。
- Word 可映射 `abstract`、`keywords`、`title_en`、`abstract_en`、`keywords_en`、`body_en`。将“摘要”“关键词”“Abstract”“Keywords”分别放在独立段落的开头。英文题名需在首节正文标题前，过长或混合字符时请检查识别结果。双语图表题按相邻段落处理，英文表题放表前，英文图题跟在中文图题之后。
- `page` 仍以毫米计。深度配置 `word.sections` 按原顺序保留以 twip 计的纸张、边距、页眉和页脚距离、栏间距，以及栏数和起始方式。默认取末节页面参数。分节排版按顺序给出每一新节首段的完整文字，每节一个 `--section-start`，须唯一且前面为普通段落。建议用明确写出的章节编号。脚本不引入原范文的脚注标记或分节关系。连续分节间一两 twip 的纸张误差会被统一。
- 分节映射用于单节生成稿，不要叠加单独封面。仅适用于 Word 输出，PDF 请用 `--pdf-engine word` 或 `--pdf-engine libreoffice`。不等宽栏、不同节内的复杂表格、浮动对象和专属页眉仍需人工复核。检查公式是否单独占页，避免标题后只剩一行。严格保留原件结构时优先填表。

## 空白格

```bash
uv run scripts/fill_docx.py form.docx --scan-cells > cells.json
uv run scripts/fill_docx.py form.docx --cells cells.json
uv run scripts/fill_docx.py form.docx --cells cells.json -o filled.docx
uv run scripts/office_check.py filled.docx --baseline form.docx
```

扫描后，保留坐标与标签，仅填写 `text`。第二条命令只列出将写入的坐标，不改文档。下面的范例定位到主文档第 1 张表、第 2 行、网格第 3 列。左侧最近的非空标签应为“课程名称”。

```json
{"1.2.3":{"label":"课程名称","text":"影像判读\n课堂练习"}}
```

编号从 1 开始，横向合并格按网格宽度计数，纵向合并格只编辑起始格。留空或删去条目即跳过。目标非空、标签变化、嵌套表、控件、域及续格不作为空格处理。已有“教学目标”等说明的格子仍需先在副本里明确标出可填部分。签名和未知信息留空。换行用 `\n`，不改变行高、合并关系或原表其他位置。保存后检查是否有固定行高截字或分页溢出。
