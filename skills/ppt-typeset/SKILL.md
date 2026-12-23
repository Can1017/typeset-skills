---
name: ppt-typeset
description: >-
  制作、套用模板、局部修订和检查中文或中英双语的可编辑 PowerPoint。
  支持从 Word、Markdown、PDF 提炼汇报，继承 PPTX/POTX 母版与占位符，制作原生图表、
  生成演讲备注和备选提问，比较多种版式与修订前后的渲染差异。
  Use for editable .pptx creation, template-based presentations, scoped revisions and visual QA.
  For standalone Word and PDF writing use doc-typeset.
---

# ppt-typeset 执行手册

从本文件所在目录运行命令。输入、输出使用项目内绝对路径。始终保留原稿，用新名称输出。以下示例中的相对路径用于在技能目录试跑。

## 开始前确认风格

1. 新做或重新设计时，先看本次要求、前文已确认的偏好、指定沿用的模板和明确的风格配置。已有风格方向就直接按要求做，以本次说明为准。未指定的细节按场景补齐。只做审查、局部修改、合稿或原样转换时沿用原稿，跳过风格提问。
2. **没有风格要求时，设计前先用一个开放式问题询问用户**，等用户答复后再定风格。主题、听众、时长或作为内容来源的附件本身不代表视觉偏好。可与其他必要问题合并，文档和 PPT 一起做时只问一次，允许两者各有风格。
3. 用户已明确交由你决定、要求直接使用默认风格，或问过后仍无具体偏好，直接交付一版均衡稿，不再追问。采用 `auto`，按用途控制信息密度，保持层次清楚、留白适中、重点突出。无人交互的批处理同样使用默认设置。

可结合任务问「这次组会的 PPT 你希望是什么风格？没有偏好的话，我会让图表清楚、文字简洁，方便现场讲解。」不要限定选项或要求用户挑参数。只有用户需要比较时才生成多版。

## 分工

助手决定听众、主线和材料取舍，核实论据与引用，审阅每页的结论是否成立。脚本仅解析本地材料、保留可编辑结构、检查对应关系并导图。需要判断资料真伪时，由模型另行查证。不要在技能中自动联网或上传原稿。

- 现场汇报用默认 `--mode talk`，读完 `.script.json` 的 `omitted`，把会改变结论的条件恢复到同页。独立阅读用 `--mode reading`，保留原句、定义和数据依据。
- 含交叉引用、公式、提示块的 Markdown 通过 Pandoc 解析。有本地 BibTeX 时用 `--bibliography`。核对真实幻灯片中的公式、编号与引文。
- 对答辩稿，模型从方法、证据与局限各提出一个真实问题，给出可回到原文的回答依据。避免把脚本给的通用问题直接当作成稿。

## 选择工作流

| 用户需要 | 操作 |
|---|---|
| 新做汇报 | 先按上面的流程确认风格，再根据听众、目标和用时确定每页的结论与证据 |
| 用报告、论文、讲义生成 | 用 `build_slides.py` 生成抽取式初稿。读原文和讲稿文件，核对原句上下文、条件、单位、图表及引用。按听众重写讲稿和提问 |
| 指定个人风格 | 将用户的描述落实到字体、配色、图文比例、留白与数据层级。预设只作起点，可按页调整，详见[视觉偏好](references/native_and_data.md) |
| 多指标与图表 | 计划里写 `indicators` 和 `primary`。针对一个指定类目用 `emphasize`。`indicator_layout` 支持 `hero`（现场汇报主数字焦点+高图表）、`rail`（侧栏）、`row`（横排）或 `auto`。数值、单位、分母和时间由模型核实 |
| 原生流程图/时间轴/架构/对比 | 在 `--plan` JSON 里写 `diagram: {"kind": "flow"|"timeline"|"layers"|"compare", ...}`（或调用 `ppt_kit.add_*_diagram()`），直接生成可点击编辑的原生 PowerPoint 形状，避免退化为静态大图 |
| 比较风格 | `--compare` 输出学术、商务、技术三种预览（支持 `--palette crimson\|swiss_slate\|deep_navy\|forest_jade\|warm_paper\|charcoal_amber` 及 `.typeset.yaml` 预设）。可加 `--sample` 先看高密度页与数据页，再决定全稿样式 |
| 矢量流程图转原生形状 | 用 `svg2pptx.py diagram.svg -o out/flow.pptx`（或 `svg2pptx.add_svg_diagram()`）把规范 SVG 架构/流程图直接编译为可点击修改的原生 DrawingML 形状 |
| 严格套模板 | 用 `extract_template.py` 读母版、固定文字、主题、版式与占位符。`build_slides.py --template` 默认按几何健康度自动择版并启用 `--example auto` 保守保留封面背景与重复边缘校标（需要纯母版传 `--example none`，易溢出陌生模板可加 `--auto-fit` 做最多两轮几何试排）。按需用 `--slots` 绑定占位符，`--template-text` 明确替换母版旧文；验收时可传 `check_pptx.py --template` 核查装饰保留 |
| 校标直接放在范例页 | 看 `example_art`，默认 `--example auto` 会保守保留首页纯图/校标和内页重复边缘装饰；指定具体范例页用 `--example N`，封面独有组合或自定义内容区域用 `--plan` 的 `keep_shapes` 和 `region` |
| 双图或三图判读 | 同一节图片默认一起排。检查图注、可比范围和 `unresolved_images`。需要试排时用 `--image-variants`，强调关键值用 `highlight`，只用已核实的数据 |
| 只参考配色或图片 | `inspect_style.py` 和 `extract_template.py --sheet` 提取参考。按需调用图像处理函数，避免把原稿内容和旧备注带进新稿 |
| 组内重名文字、单元格、原生图表 | 先读 `inspect_style.py --json` 中的 `shape_id`，通过 `revise.py --objects` 定点修改。写入后自动执行变更影响扫描（`impact_review` 列出受影响的旧值、派生占比、差值/余量与讲稿，严格模式加 `--strict-impact`），`check_pptx.py --delivery` 同步检查同页图表与指标卡一致性（`CHART_INDICATOR_MISMATCH`）。详见[原位编辑](references/native_and_data.md) |
| 修改已手改的页面 | 始终以**磁盘上当前最新 `.pptx`** 为输入，绝不读取历史旧备份覆盖现行文件。优先用 `revise.py`（支持 `--edits` 改文字、`--images` 原位换图并自动光栅化 SVG/PDF、`--notes` 改备注）自动备份并保留所有字体、坐标与未改页字节；**严禁对用户已微调的页面调用 `clear_slide_shapes()` 清空重建**。确需整页重排前先读[排错手册](references/pptx_cn_pitfalls.md) |
| 调序、删页、清理与合稿 | 用 `manage_slides.py`（`--order 1,3,3,2` / `--drop 5` / `--clean` 清理未用媒体与孤立部件 / `--merge part2.pptx` 合并两份演示文稿并完整保留各自母版、主题、媒体与备注） |
| 只做审查 | 只运行静态检查和导图，不改用户文稿。给出页码、问题、证据和建议 |

## 版式选择

- 现场稿先写每页需要读者记住的判断和证据。正文避免和讲稿逐字重复。把补充推导移至备注，保留会改变结论的限定条件。
- 开场聚焦一至两个已核实的指标，交给 `--focus`。数字、量纲和对应标签由模型核对。用户要求按表制图时用 `--plan` 明确指定页码、图表类型、讲稿和时长。
- 新稿使用母版下的封面、正文、图文、数据对照、步骤、关键指标和结论布局。默认不加通栏色条。图片可用来解释内容，优先完整显示原图。不要为了变换版式而裁掉证据。
- 可用数字与单位的字号差、照片比例及单个数据点的对比突出重点。默认无指标色底，个别页面需要时可加 `surface: band`。连看几页，检查重复装饰是否压过内容。
- 模板稿尊重模板原来的装饰、色板和声明。先查 `fixed_text`，按需替换旧项目名。检查真实投影下的字重、对比、留白和页间节奏。`render.json` 的 `design` 提供检查线索。

短汇报可用 `--scenario briefing` 前移明确标出的重点页，保留显式封面。课堂用 `--scenario lesson` 维持问题、观察、答案的先后。页面计划按重排前编号。检查结果中的 `original_page` 和讲稿衔接。

缺图时指出缺少的画面和用途。模型负责取舍、授权核实及是否调用外部工具。脚本只使用本地素材。不要把统计口径、关键数值或例外条件缩进来源行。复核 `SMALL_FIGURE`、`REPEATED_FIGURE` 和 `SOURCE_AT_EDGE`，按内容决定有意重复是否合理。

## 常用命令

```bash
uv run scripts/build_slides.py examples/brief.md --seconds 90 -o out/talk.pptx
uv run scripts/check_pptx.py out/talk.pptx --delivery --report out/check.json
uv run scripts/inspect_pptx.py out/talk.pptx --sheet --out-dir out/preview
```

[工作流与限制](references/workflows.md)给出套版、增量修订、视觉对比和输入范围。[可运行示例](examples/demo_deck.py)包含原生图表、三线表和上下标。[实测截图](README.md)用于比较版式。

## 交付前

- 新文件和讲稿都用未占用路径。模板自动重排窄幅占位符后，检查表格与图文区的大小。纯色暗底表格核对强调行，长时间轴和分层标题核对断行。陌生模板先检查装饰是否适合复用，若用户只允许母版，用 `--example none`。核对暗底文字、长标题、纵排框、每页标识和数字单位。显式指定 `--layout`、`--slots` 或示例 ID 优先。预计放不下时拆页或精简说明。
- 讲稿时长在计划的 `seconds` 中填写，`notes` 放讲稿原文。改数使用 `--strict-impact`，其他相关页用 `--impact-pages 1,4-5` 指定。复核 `impact_review` 中的分母、舍入、同页表格及备注，不做全局数字替换。阻断后读控制台提示，可复用输出路径。需要留下诊断时指定未占用的 `--impact-report review.json`。
- `--verify-render` 在单套构建交付前检查实际渲染。严格检查会阻断可识别的文字缺失和碰撞。已生成的稿件用 `inspect_pptx.py --strict` 读取实际渲染警告，逐项确认 `MISSING_RENDERED_TEXT`、`LOW_CONTRAST`、`RENDERED_TEXT_OVERLAP`，并查看 `render.json` 中的设计复核项。

1. 每页给出一个明确主题。核对数字来源、统计口径、日期和单位。区分模拟数据与真实观测，缺少数据时不补造。图表优先使用可编辑数据，给图片和图表写清说明。
2. 默认中英文混排用相同的 `a:latin` 和 `a:ea`，数字可另用西文字体；新建非外部模板稿件时用 `ppt_kit.set_theme_fonts(prs)` 同步写入主题字体以防手改回退。原生模板尊重主题字体。用 `_{ij}` 和 `^{-2}` 表示上下标。优先简明标题、开放留白和清晰的阅读顺序，详见[设计指南](references/design_and_layout.md)。
3. 用 `inspect_style.py --include-notes --json`（或 `--json out/style.json`）私下回读。核验图表缓存、单位、标题与对应表格是否一致。打开保存后的备注核验讲稿、时长和引用。未嵌入中文字体时，交付建议同步附带导出的 PDF 备用版以防换机错位。公开分享前可用 `manage_slides.py --clean` 清理未用媒体与孤立部件，并检查旧备注、隐藏页、母版页脚、文件名和外部链接。备份与内部报告不要随稿外发。
4. 运行静态检查和实际渲染。查看每页并关注 `inspect_pptx.py` 报出的 `CJK_LINE_PUNCT`（含孤立标点）、`SPLIT_NUMBER_UNIT`（数字与单位/日期跨行）、`RENDERED_TEXT_OVERLAP`（渲染后真实文字碰撞）与 `FONT_SUBSTITUTION` 告警，以及 `design_review` 的页间边距一致性与重复版式提示。修正后重新导出。标明实际使用的引擎、待复核警告和未能渲染的隐藏页。不能把静态通过当成视觉验收完成。
