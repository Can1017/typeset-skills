# ppt-typeset

用中文或中英混排的材料制作可编辑的 PowerPoint。既可以从原文生成汇报初稿，也可以套用母版、局部改稿，或只检查已有文件。工具在本机运行。演示稿、备份、讲稿和导图由你保管。

[AI 执行手册](SKILL.md) · [输入与功能边界](references/workflows.md) · [版式指南](references/design_and_layout.md) · [合集安装说明](https://github.com/Can1017/typeset-skills)

## 先看成品

下图由 macOS 上的 Microsoft PowerPoint 打开 [三页示例](examples/demo_deck.py) 后导出。第三页的表格可以逐格改，柱状图可以在 PowerPoint 中选择「编辑数据」。数字均为演示数据。

![PowerPoint 实测，含封面、双栏和可编辑图表](docs/powerpoint.jpg)

安装 [uv](https://docs.astral.sh/uv/)，在本目录运行。脚本自动准备 Python 依赖。预览需要本机 PowerPoint（macOS）或 LibreOffice Impress，以及可用中文字体。新建与修订均使用新的文件名。

```bash
# 环境自检（检查 uv、中文字体、PowerPoint / LibreOffice）
uv run scripts/doctor.py
uv run examples/demo_deck.py -o out/demo.pptx
uv run scripts/check_pptx.py out/demo.pptx --delivery --report out/check.json
uv run scripts/inspect_pptx.py out/demo.pptx --sheet --out-dir out/preview
```

环境诊断只检查工具和字体的可用性。首次导出仍可能需要系统授权。请保存新稿到空闲路径，PPT 与配套讲稿文件会一起检查。随包提供 [版本号](VERSION) 和 [MIT 授权](LICENSE)。

## 从文档到汇报

可以直接说「用这份讲义做 6 分钟课堂汇报，像科学杂志一样用大图讲故事，公式推导放备注」。只给讲义、没有说明视觉方向时，助手会先问一次。回复「你来定」即可得到一份适合现场观看的均衡稿。指定沿用模板或只改已有页面时，助手会尊重原版式。直接运行命令不会弹出问题。

```bash
uv run scripts/build_slides.py examples/brief.md --seconds 90 -o out/talk.pptx
uv run scripts/build_slides.py examples/brief.md --seconds 90 --compare -o out/choices
uv run scripts/extract_template.py school.pptx --out-dir out/assets --sheet
uv run scripts/build_slides.py report.docx --template school.pptx --layout 1:2 -o out/report.pptx
```

`--compare` 用同一份[虚构的图书馆观察记录](examples/brief.md)试排三版。下图均为 PowerPoint 实测。每版有独立文稿、逐页图和讲稿，建议先看图再决定。

**学术版**使用浅底和衬线标题。资料位置保留在备注，可用 `--credit` 显示来源。

![学术版](docs/academic.jpg)

**商务版**把表格移到左侧，标题突出观察结果。

![商务版](docs/business.jpg)

**技术版**使用深蓝主题，步骤页用编号组织内容。

![技术版](docs/technical.jpg)

命令按段落或页面抽取原句，生成供编辑的初稿。请核对 `.script.json` 中的摘录、页码、表格、讲稿、建议秒数与备选提问。PDF 中的图表以源页图保留，不推测原数据。脚本不会替你判断因果关系或资料可信度。

## 初稿、试排和交付

```bash
uv run scripts/build_slides.py report.md --template school.pptx -o out/first.pptx
uv run scripts/check_pptx.py out/first.pptx --template school.pptx --delivery
uv run scripts/inspect_pptx.py out/first.pptx --sheet --strict --out-dir out/review
uv run scripts/build_slides.py report.md --template school.pptx --auto-fit --verify-render -o out/final.pptx
```

第一条只指定模板。工具会尝试复用原生母版、横排标题、封面图片和重复标识。样例页有敏感图片时，先用 `--example none` 禁止自动复制。`--auto-fit` 最多两轮检查文本框几何关系。`--verify-render` 在写入单套成品前调用本机渲染器，严重结构问题或渲染警告会中止交付。请看实际页面，核对角落标识、裁切、标题、每个数字和页脚。

遇到沿用窄幅版式的宽屏模板，自动布局会保留标题占位符和母版，重新分配正文、表格和图片区域。指定 `--layout` 或 `--slots` 时以手动绑定为准。已识别的纯色暗底会使用深色表格、浅色字和交替行底色。渐变或照片背景仍要目视核对。

主指标加图表可用 `indicator_layout: "hero"`。可编辑流程、时间轴、架构和方案比较的输入见[原生数据和图示](references/native_and_data.md)。更新图表后用 `--strict-impact` 检查潜在旧值，需要时用 `--impact-pages 1,4-5` 加查其他页。模型判断统计口径和是否要修改，脚本不会擅自改写未选对象。

```bash
uv run scripts/revise.py current.pptx --objects edits.json --keep 1 --impact-pages 1 \
  --strict-impact --impact-report out/impact.json -o out/updated.pptx
```

`edits.json` 是对象操作文件，格式见[按对象改数](references/native_and_data.md#改数后如何复核)。校验失败不会留下成品、默认备份、变更记录或对比目录。若上例因旧值阻断，只会额外写出指定的 `out/impact.json`。修正后可沿用 `-o` 路径，移除诊断参数或换一个空闲的诊断路径。

## 用现成模板做图文对照

例如「沿用第 5 页的校标和页饰。两张卫星图同尺度并排，保留机位和日期。生成两种图文顺序供选择」。先核对清单中的 `example_art`，再从用户许可的示例页复制装饰。

```bash
uv run scripts/extract_template.py school.pptx --out-dir out/inventory --sheet
uv run scripts/build_slides.py lesson.md --template school.pptx --example 5 --image-variants -o out/choices-images
uv run scripts/build_slides.py lesson.md --template school.pptx --example 5 --scenario lesson -o out/class.pptx
```

[图组、可编辑数字和示例页的参数](references/workflows.md#图片和示例页)

## 按需要安排数据和图表

用[自习室教学示例](examples/metrics.md)和[逐页计划](examples/indicators.json)生成一份汇报。数字、图表和说明都能在 PowerPoint 中继续编辑。

```bash
uv run scripts/build_slides.py examples/metrics.md --plan examples/indicators.json -o out/metrics.pptx
```

<details>
<summary>可选示例 · 同一组数据怎样突出不同重点</summary>

| 横排指标便于逐项核对 | 侧栏为图表留出更多高度 |
|---|---|
| ![指标横排](docs/metrics-plain.jpg) | ![指标侧栏](docs/metrics-vivid.jpg) |

两图由 PowerPoint 导出。需要比较不同表达方式时可用 `--compare-tones` 试排，也可以单独选择布局、色板和强调方式。

</details>

[视觉偏好、数据层级和原生对象编辑](references/native_and_data.md)

## 局部改稿并比较

例如保留第 1、3 页，只修改第 2 页标题。先生成上面的三页示例，再运行以下命令。

```bash
uv run scripts/inspect_style.py out/demo.pptx --slides 1-3 --json out/style.json
printf '%s\n' '{"2":{"开放式双栏排版示例":"双栏如何安排阅读顺序"}}' > out/edits.json
uv run scripts/revise.py out/demo.pptx --edits out/edits.json --keep 1,3 -o out/v2.pptx
uv run scripts/check_pptx.py out/v2.pptx --delivery
```

输出包括原稿备份、变更清单、修改前后对照图和新稿。文字替换要求唯一匹配。还支持原位换图、更新已有备注。未指定的页默认锁定。若保留页有意外变化则停止发布新稿。需要重新设计整页时请看[增量修订说明](references/pptx_cn_pitfalls.md#4-增量更新工作流保护用户手工编辑)。

## 验收与环境

- `--strict` 保留原有行为，遇到错误返回非零。`--delivery` 遇到警告也返回非零。重叠、溢出和孤行是估计值，需对照实际渲染判断。
- 在 Mac 上使用专用缓存目录并预建目标 PDF，减少 Office 逐文件授权。每次使用唯一名称，清理仅针对本次副本。首次自动化授权仍由系统决定。无需授予全磁盘访问权限。无人值守预览可加 `--engine libreoffice`。
- 静态检查不证明真实字体可用。逐页复看拼图与大图，改后重新导出。以本次 `render.json` 的清单为准，优先使用新的输出目录。
- [模板和原生图表接口](references/workflows.md) · [中文字体与图片处理](references/pptx_cn_pitfalls.md)

运行完整回归，需安装 Pandoc、LibreOffice 和中日韩字体才能覆盖其导出测试。

```bash
uv run --with "python-pptx>=1.0.2" --with "python-docx>=1.2" --with pillow --with pymupdf --with pytest python -m pytest -q tests
```

## 把讲义中的公式和引用带入汇报

复杂 Markdown、公式和本地 BibTeX 需要 Pandoc，可用 `PANDOC_BIN` 指定。将下方路径替换为你的本地稿件与 `.bib` 文献库：

```bash
uv run scripts/build_slides.py /abs/path/to/paper.md --bibliography /abs/path/to/refs.bib --mode talk -o out/research.pptx
uv run scripts/build_slides.py examples/brief.md --mode reading --compare --sample -o out/samples
uv run scripts/inspect_style.py out/research.pptx --json out/structure.json
uv run scripts/check_pptx.py out/research.pptx --delivery
```

![用 PowerPoint 渲染的原生公式、表号和表格](docs/equation.png)

原生分类图表示例包含饼图、圆环图、堆叠柱形图和面积图。数值为虚构演示数据。制作方法见[工作流](references/workflows.md)。

![四种新增原生图表的 PowerPoint 实测](docs/charts.png)

## 直接试用两分钟决策汇报

[原稿](examples/decision.md) · [两个核心指标](examples/metrics.json) · [逐页方案](examples/decision-plan.json) · [如何套用外部模板](references/workflows.md#从真实版式开始)

```bash
uv run scripts/build_slides.py examples/decision.md --focus examples/metrics.json --plan examples/decision-plan.json --seconds 120 --credit "北苑食堂午餐试点记录（虚构数据）" -o out/decision.pptx
uv run scripts/inspect_pptx.py out/decision.pptx --sheet --out-dir out/decision
```

![Microsoft PowerPoint 实测的三页决策汇报](docs/layouts.jpg)

这份稿件用深色首尾页和浅色证据页。第二页的柱图由原表明确指定转换，源数据在嵌入工作簿中。没有现成模板时，程序在 PowerPoint 母版下注册七个命名版式，支持后续套用。已有模板可按命名布局、占位符和静态文字清单处理。
