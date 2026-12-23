# 模板、导入、修订与验收

## 陌生模板的检查顺序

1. 先用 `extract_template.py` 检查固定文字、图片、组合和占位符。自动选版跳过可识别的竖排版式，优先保留带宽幅校标背景的封面与正文页。原生模板颜色、常见色块和页眉图边缘颜色仅作候选。品牌要求严格时明确给出 `accent` 与 `ink`。
2. 对照样例页逐页查看封面和内容。`check_pptx.py --template school.pptx --delivery` 会比较示例图像、位置与颜色指纹。明确不保留的装饰需另行记录，母版背景需看渲染图。工具无法推断所有复杂组合和透明渐变。
3. 自动选取的标题与正文冲突，或在宽屏上仍占据旧的窄画幅时，会在保留母版和标题的基础上重排内容。用户明确指定的布局和占位符优先。纯色暗底使用深色表格。遇到图片或渐变背景时人工检查对比度。
4. 先看 `--auto-fit` 的结果。模板留白不足时改用更宽的版式。`--verify-render` 适用于单套成品。若提示截断，先看 `inspect_pptx.py --sheet` 的原始预览，避免为消除警告而盲目缩字。`--strict` 和 `--verify-render` 会将可识别的缺字片段 `MISSING_RENDERED_TEXT` 列为问题。`RENDERED_TEXT_OVERLAP` 同时检查行间重叠和文字溢入相邻文本框的情况。后者要求可唯一匹配的文字、明确坐标和未旋转的顶层框。复杂组合、旋转、重复短标签与轮廓文字仍需看图。

## 输入与讲稿

```bash
uv run scripts/build_slides.py examples/brief.md --style business --seconds 90 -o out/brief.pptx
uv run scripts/build_slides.py paper.pdf --seconds 360 -o out/paper.pptx
uv run scripts/build_slides.py report.docx --compare --engine libreoffice -o out/styles
```

| 输入 | 如何抽取 | 需要人工复核 |
|---|---|---|
| Markdown | 按标题分段，读取管道表、同目录及下级目录的本地图片、行内链接，标记行号 | 支持围栏代码，远程图片只保留引用，复杂表格与脚注另查 |
| Word DOCX | 按标题样式分段，抽取正文、超链接、段内图片、简单表格与常见分类图的缓存数据。§ 后为文档块序号 | 复杂浮动对象、合并单元格、页眉、脚注、图例单位与缺失数据需查原文。堆叠、组合等复杂图不自动转换 |
| PDF | 按物理页提取文本层与链接，有图、矢量内容或无文字层的页保留源页图 | 不做 OCR 或反推图表数值。双栏顺序、裁切和扫描页需复核 |

默认每页分配 45 秒。给定总秒数后按文字量和图表加权分配。现场版优先选前三句、公式、图表标题以及带有常见限制词的句子和相邻前文，其他句子移入备注与 `omitted`。阅读版保留抽取出的全部正文。过长段落拆页。每个原生图表单独成页，图片可同页成组，长表每六行续页。段落拆页时不重复最后一个素材。讲稿、问题与引用写入备注和同名 `.script.json`。后者还包含原段落摘录，供复核使用。演讲前按实际语速试讲。证据不足的结论回原文查证。

### 公式与引文

Markdown 含特殊标记时需安装 Pandoc。通过与文档技能相同的 Lua 规则读取交叉引用和编号，公式转成原生 Office Math，保留可编辑的简单表格。Word 普通段落内公式也会移入幻灯片。复杂公式阵列、含公式的 Word 表格、合并 Markdown 表格请拆开后导入。代码过宽时脚本要求先缩短。只把文献键用于本地引用定位，`--bibliography file.bib` 可格式化本地作者与年份。题名、出版信息和结论可信度需由模型回原文确认。

### 数据复核

`inspect_style.py --json out/style.json` 可查看图表系列、分类、缓存值与原生公式数量。添加 `--include-notes` 才会导出备注正文，避免随公开文稿分享。静态检查可发现包内断链、部分工作簿单列区域与缓存不一致。只在同页表格的第一列完整匹配类别、且指标列能唯一定位时，才做数值和常见单位比较。四舍五入按表格精度估算，百分数、分母和多时期数据请人工复核。模型另行检查标题中的最高、最低、增长等判断。

## 模板

```bash
uv run scripts/extract_template.py school.potx --out-dir out/assets --sheet
uv run scripts/inspect_style.py edited.pptx --slides 1,3-5 --json out/style.json
uv run scripts/build_slides.py examples/brief.md --template school.potx --layout 1:2 -o out/school.pptx
```

查看 `template_manifest.json` 的 `masters`、`layouts`、`placeholders`、`colors`、`fonts` 与 `order`。版式号按母版内顺序从 1 开始。省略 `--layout` 自动选择包含标题和正文或内容框的版式。原生母版、背景、主题、占位符和母版上的标识继续生效。默认在各母版中按素材数量优先选单栏或双栏。全局 `--layout` 可覆盖自动选择，`--layouts plan.json` 的优先级更高，例如 `{"1":"1:1","3":"2:4"}`。版式需要标题及正文、内容或副标题槽位，使用封面时请先确认文字量。默认移除示例页。需要复用页内装饰时，先看 example_art，再用 --example 或逐页计划。所选版式曾启用且不含外部关系的日期、页码字段及页脚文字可随版式复制，交付前检查是否需要改动。只有一个正文框时遇图表会在框内分栏。宏、链接到旧幻灯片的母版和缺少必要占位符的版式需先处理。

## 原生组件

依赖 `python-pptx`、`Pillow`。将本技能的 `scripts` 加入 Python 模块路径，在创建 slide 后可调用以下接口。除 `column`、`bar`、`line`，还可用 `stacked`、`area`、`pie` 和 `doughnut`。饼图和圆环图只接收一组非负数据，合计需大于零。序列长度必须等于类别数量。源图只有图片时，保留原图和出处。

```python
import ppt_kit as kit
kit.add_chart(slide, .8, 1.6, 7, 4,
              ["一楼", "三楼"], {"空座": [6, 24]},
              kind="column", title="空座数（个）",
              alt="虚构示例，一楼 6 个空座，三楼 24 个。")
kit.add_notes(slide, "建议 30 秒。说明两个楼层座位总数相同，比较只覆盖一次观察。")
```

## 保留页和视觉比较

```bash
uv run scripts/revise.py old.pptx --edits edits.json --images images.json --notes notes.json --keep 1,3-4 -o out/new.pptx
uv run scripts/inspect_pptx.py out/new.pptx --baseline old.pptx --allow-changes 2 --out-dir out/compare --sheet
```

`edits.json` 例如 `{"2":{"旧标题":"新标题"}}`；`images.json` 例如 `{"5":{"1":"/abs/new_fig.png"}}`（键支持 1 开始的图片序号或精确形状名，替换时自动按新图比例居中适配原图框，若原媒体被其他页共享或扩展名不同则自动分配新媒体文件，绝不污染其他页）；`notes.json` 例如 `{"1":"新演讲备注"}`。三项参数可任选其一或组合使用。按展示顺序编号，包含隐藏页。只改普通段落里的唯一匹配，可跨文本片段，替换部分沿用首个匹配片段的样式（完整保留用户手调的字体、`panose` 与文本框坐标）。找不到或匹配多处均停止。保留页、未改图片、图表、关系与备注等未编辑部件的解压字节逐项比较。使用 `--no-render` 只做结构核对，交付前仍需视觉验收。

默认先用同一引擎导出两版，按页序和内部 ID 识别变化。通道差大于 12 的像素比例超过 `--threshold`（默认 0.0001）才记为变化。查看 `change_XX.png` 左边原稿和右边新稿。插页、主题变化和动态日期可能导致额外差异。不可见页没有像素比较，检查 `unrendered`。出现意外变化时，`revise.py` 撤销本次输出，保留原文件，可在调整后用同一路径复测。需要单独检查两个已有文件时用 `inspect_pptx.py --baseline`。

## 排错顺序

1. 查结构报告的页码、备注字数、时长、未引用媒体、文字越界和字体。组合框支持平移和缩放，旋转、复杂文字环绕、图表内部标签和主题字号仍需目视。主题字体是声明值，不能据此判断实际字形。
2. 查 `render.json` 的 `pages_detail`、`issues` 与 `changes`。文件名使用原页码。导出页数无法匹配可见页数或总页数时停止。近白、纯色、缺失字形和中文文本层异常需要人工核对，轮廓化文字可能误报。
3. macOS 使用 `~/Library/Caches/ppt-typeset/PowerPoint` 临时存放唯一副本和预建的空 PDF。可用 `PPT_TYPESET_STAGE` 指定自己拥有、权限为 0700 的专用目录。Office 如需授权，仅授权本次文件或该专用目录。首次使用、系统策略或 Office 版本差异仍可能触发提示。导出仅关闭经路径核实的副本，异常中断后可检查目录是否残留副本。
4. 不适合弹窗的批处理选 `--engine libreoffice`。在 Mac 上没有自定义 Fontconfig 时导出进程会临时加载系统和用户字体目录。Linux 建议安装 `fonts-noto-cjk`。最终在目标投影环境中复看。

设计与测试参考了 [Anthropic 的 PPTX 技能](https://github.com/anthropics/skills/blob/main/skills/pptx/SKILL.md)中的逐页复查与修订后重导出方法，以及 OpenAI Presentations 技能对母版、可编辑证据、讲稿和来源核对的要求。实现及测试为本项目编写。

## 从真实版式开始

`extract_template.py` 输出的 `template_manifest.json` 包含各母版、版式及占位符的名称、几何位置、类型和 `idx`，以及母版和布局中的固定文字 `fixed_text`。编号不一定从零开始，不能拿第几个形状代替占位符索引。

| 文件参数 | 示例内容 | 行为 |
|---|---|---|
| `--layouts` | `{"1":"Request","2":"1:3"}` | 使用唯一名称，或从 1 开始的母版号和版式号 |
| `--slots` | `{"default":{"title":102,"body":103},"2":{"title":0,"body":2,"media":1}}` | 按页使用占位符 idx，可指定 title、body、media、source、section。逐页项整体替代 default |
| `--template-text` | `{"旧项目名":"新项目名"}` | 匹配完整静态段落，替换全部同名项，保留首个文本片段格式。含链接的目标需手工处理 |

```bash
uv run scripts/extract_template.py school.pptx --out-dir out/catalog --sheet
uv run scripts/build_slides.py talk.md --template school.pptx --layouts layouts.json --slots slots.json --template-text replace.json -o out/talk.pptx
```

不传替换字典时原有母版文字保留。原件不变。交付前要检查未替换的固定声明、页脚文字和示例背景。图文版式优先使用原生图片占位符，`--image-fit contain` 保留整个画面，`cover` 只对真实图片占位符执行裁切。表格、代码和图表按选定区域重新生成，可编辑图表保留工作簿。复杂设计、动画和原表格特效仍需实机复核。

## 现场稿的选材与节奏

交互创作先按[开始前确认风格](../SKILL.md#开始前确认风格)处理。直接运行脚本时不提问。无模板且未显式选择时，脚本结合项目配置、标题、关键指标和代码块选择版式。原稿文件名和行号留在备注，公开来源可用 `--credit`。

`--focus` 接受按页的一至两组数字和说明，限纯文字页。`--plan` 接受按页的 `section`、`credit`、`role`、`notes`、`seconds` 或 `chart`，可同时使用。`role` 取 cover、content、data、picture、steps、focus、closing。逐页秒数须填全且与总时长一致。转换表格时第一列是唯一类别，其余列为原始数值，单位写在表头。百分数字符串和重复类别会被拒绝。原始表格留在讲稿 JSON，勿将私人记录直接外发。

`render.json` 的 `pages_detail[].design` 包含标题与正文的字号比、细字、均匀底色上的低对比提示、文字左边界和纵向分布。`design.longest_repeat` 记录重复版式长度。启发式指标只用于复查，不能判断叙事和审美。文字小于 12 磅、颜色复杂或连续四页使用同一布局时，尤其要看实际画面。

## 图片和示例页

先查看模板清单和示例页，再决定是否复制页内装饰。只要母版时保持默认，校徽直接贴在示例页上时启用 `--example`。从零制作可省略模板和示例页参数。

```bash
uv run scripts/extract_template.py school.pptx --out-dir out/ref --sheet
uv run scripts/build_slides.py lesson.md --template school.pptx --example 5 --image-group pair --image-variants -o out/options
uv run scripts/build_slides.py lesson.md --template school.pptx --plan plan.json --scenario lesson -o out/lesson.pptx
uv run scripts/check_pptx.py out/lesson.pptx --delivery --report out/lesson-check.json
uv run scripts/inspect_pptx.py out/lesson.pptx --sheet --out-dir out/lesson-preview
```

`example_art` 的键是模板原始页码，从 1 开始。每个候选对象都有 ID、位置、重复页数及建议标志。自动模式会选取首张可见样例中的大幅照片、侧栏底色及重复边缘标识。选择 `--example none` 可关闭样例装饰。指定数字页时默认只借用重复边缘装饰。指定 `keep_shapes` 可明确选择封面背景或单次出现的图形，空列表表示不复制装饰。只支持无正文、无动作的普通顶层形状和常见嵌入式位图。可用 keep_shapes 明确选择不含文字和连接线的简单组合，按原始组坐标保留嵌套和位图。组合不参与自动推荐。含文字的复杂组合、旧备注和动画不会随示例页迁移。若需保留这些对象，使用[原位编辑](native_and_data.md)。位图本身可能包含姓名或旧项目名，需目视确认。

一个两页的计划可以这样写。ID 仅作演示，使用前要换成实际清单中的 ID。区域按左、上、宽、高填写，单位英寸。

```json
{
  "1":{"role":"cover","example":1,"keep_shapes":[42,40,3],"region":[8,2,5,3],"ink":"FFFFFF","seconds":20},
  "2":{"example":5,"visual":"right","highlight":["4 米","第 2 次水平航程"],"accent":"970008","credit":"NASA 飞行日志","seconds":40}
}
```

- 输入同一标题下连续两张或三张图片，默认等宽分区并排。超过三张时按两张分组。图片来自同一节也可能用途不同，按标题拆开或指定 `--image-group single`。支持 `auto`、`single`、`pair`、`triple`。原图比例不同时完整显示，不保证地理比例尺相同。
- 单图可以用 `left`、`right` 或 `top`。双图和三图用 `compare` 将说明放在图片上方，或 `top` 将图片放在说明上方。默认完整显示图片。明确要裁满时使用 `--image-fit cover`，可用 `"point":[0.5,0.9]` 把关注点靠下，坐标从左上角的 0 到右下角的 1。成组图共用关注点。避免对证据图裁切。
- `--image-variants` 在新目录输出各候选 PPTX 和预览，需本地渲染引擎。位置选择与实际排版引擎有关。手工绑定 `--slots` 默认单图，不与重新编排的图组、重点数字或示例页组合。示例页本身决定版式，不能再为同一页指定 `--layout`。图文编排保留母版及可用的标题框，在内容区域另放可编辑文本、原生图表和图片。模板有页脚、固定声明或右侧校标时先看导图，必要时用 `region` 避让。
- `highlight` 是作者指定的数值和标签，可以与图表同页。资料来源单独放 `credit`。限时汇报可用 `--scenario briefing` 前移第一张显式重点页，保留标记为 `cover` 的首页。教学用 `--scenario lesson` 保留顺序。以原顺序配置计划，核对讲稿中的“下一页”和 `original_page`。若要按页固定槽位或逐页指定母版版式，保持原顺序。
- 读回 `pictures` 的图注和原始尺寸、`kept_art`、`unresolved_images`、`omitted`。缺图时记录用途并另找素材。常见 PNG 和 JPEG 会保留原始文件数据，公开前留意图片元数据。脚本不自动联网或生图。
- `SMALL_FIGURE` 提示正文区带图注、图片占位符等证据图的面积不足页面 5.5%。`REPEATED_FIGURE` 提示同一图片连续三页出现。`SOURCE_AT_EDGE` 提示贴边的来源文字。规则只用于发现复核点，母版、装饰、旋转和有意重复的讲解图需结合实际显示判断。别把检查无报错当成投影效果合格。
