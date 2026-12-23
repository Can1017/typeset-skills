# 视觉偏好、可编辑指标与原生模板修改

## 选择表达强度

先按[开始前确认风格](../SKILL.md#开始前确认风格)了解意图。用户可以自由描述想要的效果。例如“像展览图录，留足看图的空间”可以采用大图、简短图注和少量文字。“供会后查阅”可以给表格更多空间，保留单位和口径。下面是可组合的工具参数，无需让用户选择。

| 选项 | 效果 |
|---|---|
| `--tone auto` | 延续默认的文体、主题与模板设置 |
| `--tone plain` | 克制用色，数字与单位同级，便于逐项阅读 |
| `--tone vivid` | 拉开数字和单位字号，突出主指标。无外部模板时可用强调色封面和结束页 |
| `--compare-tones` | 在一个新目录中导出两版源文件、每页预览、讲稿与 PDF。需安装 PowerPoint 或 LibreOffice |

项目有固定偏好时，可在 `.typeset.yaml` 的 `ppt:` 下设置 `style`、`palette` 或 `tone`。单次命令覆盖项目设置，逐页计划的 `tone` 覆盖全稿。只有要求比较时才试排多版。外部模板保留自带母版和装饰，深色内容区域请设置合适的 `ink` 与 `accent`。严格使用手动槽位时保持原版式。

默认让数字直接落在页面上。仅在有特殊需要的一页添加 `"surface":"band"`，作用于该页的 `highlight` 或 `indicators`。短汇报宜先看整套缩略图，检查重复底色是否分散了对主要信息的注意力。

## 用数字和原生图表讲清同一件事

[完整提示材料](../examples/metrics.md) · [可运行计划](../examples/indicators.json)

```bash
uv run scripts/build_slides.py examples/metrics.md --plan examples/indicators.json -o out/metrics.pptx
uv run scripts/check_pptx.py out/metrics.pptx --delivery
```

每页 `indicators` 接受 1 到 4 组已核实的 `value`、`label` 和可选的 `detail`。在值中保留量纲，说明处写分母、时期或统计范围。`primary` 从 1 起，默认强调第一项。`emphasize` 必须精确匹配一个类目，适用于单系列柱形、条形图和表格首列。核对类目与指标的关系由作者负责。不同单位不要共用一根数轴。

```json
{
  "2": {
    "chart": "column",
    "indicator_layout": "auto",
    "primary": 1,
    "indicators": [
      {"value": "128 人", "label": "周二到场", "detail": "20 时观察"},
      {"value": "71.1%", "label": "占全部席位", "detail": "128 ÷ 180"}
    ],
    "emphasize": "周二"
  }
}
```

`row` 将指标横排。`rail` 在图表旁纵排 1 到 3 项。布局自动选择时，`tone: vivid` 且空间充足的宽屏图表页尝试侧栏，其他情况横排。需要确定位置时可单独指定布局。单项数据可使用 `highlight`。同一页不要混用 `highlight`、`--focus` 和 `indicators`。重点数字不会从正文自动推算。表格或图表改变后，记得同步口播、图注、重点数字和无障碍说明。

## 在原生演示稿中局部替换

先确认磁盘上的当前版本。先用 `inspect_style.py` 列出每页对象 ID、所在组合、坐标和现有值。用 `revise.py` 修改所选对象，保留其余内容。对已有模板中反复出现的同名标签，按 ID 区分各个实例。原文件、备份和比对记录都保留在本地。

```bash
uv run scripts/inspect_style.py original.pptx --include-notes --json out/inventory.json
uv run scripts/revise.py original.pptx --objects edits.json --keep 1-2 -o out/updated.pptx
uv run scripts/check_pptx.py out/updated.pptx --delivery
```

以下 ID 只作示例。页码、表格行列及系列从 1 开始。ID 取清单中的 `shape_id`，它是该页内的原生对象编号，不能用图层顺序或数组索引代替。改稿前重新读清单。

```json
{
  "3": [
    {"id": 32, "old": "阶段一", "new": "四月试飞"},
    {"id": 8, "cell": [3, 3], "old": "42.5 ms", "new": "35.0 ms"},
    {"id": 12, "series": 1, "expected": [100, 42.5, 18.2], "values": [100, 35, 18.2], "alt": "示例延迟依次为 100、35 和 18.2 毫秒"}
  ]
}
```

- **组合与表格**。可编辑嵌套组内的具体文本框。只替换单个段落中唯一匹配的文字，保留位置、动画引用和未改的文本格式。表格按目标格的完整旧值校验，普通空格可用空字符串填写。合并单元格选起始格。同一页不能同时使用 `--edits` 和 `--objects`。
- **原生图表**。数据长度必须与原来的工作簿范围一致。支持常规分类柱形、条形、折线、面积、饼图和环图的内嵌 XLSX 单列数值。工具核对缓存和原值，再更新工作表与图表缓存。遇到共享图表、公式工作表、外部链接、稀疏序列或复杂引用时停止。仅在表头、系列和类目能对应时检查同页表格差异。自定义标签、说明和备注仍需人工核对。
- **复制**。用 `manage_slides.py --order 1,2,3,3` 复制页面时，常规原生图表与工作簿会分离。随后再按输出页码改第 4 页，原来第 3 页的数据不动。为避免干扰已手改页面，复杂母版和 SmartArt 不会被强行拆解。
- **图片**。原有 `--images` 接受图片序号或名称，也可按对象 ID 使用 `{"3":{"#21":{"path":"/abs/photo.jpg","fit":"cover","point":[0.5,0.8],"alt":"图像说明"}}}`。默认完整显示。原框裁满需显式选 cover。链接图、缺少坐标的占位符以及含 SVG 和位图双重表示的对象应另行处理。
- **新稿**。要把纯装饰带到新稿，用 `extract_template.py` 看 `example_art`。简单的无文字、无连接线组合可用 `keep_shapes` 明确指定。含原文的组合请选择上述原位编辑流程。
- **复核**。检查 `.changes.json` 的 `changed_parts` 和渲染差异。保留页应无变化。检查长标题、字号、同页数字、链接、旧备注和旧项目信息。已有文件包含非标准字体或出血时，先与原文件比较，再决定需要哪些处理。
