---
name: ppt-typeset
description: >-
  规划、制作、增量修订并视觉验收中文或中英双语可编辑 PPT（.pptx），适用于课程汇报、学术答辩、技术分享与项目评审。
  支持先定大纲与时间节奏、轻借用现有 PPT 模板素材、保留用户手工修改做局部增量更新、统一思源宋体/黑体等中文字体双字段绑定，
  以及通过静态体检（check_pptx.py）和本机 PowerPoint / LibreOffice 导图（inspect_pptx.py）完成逐页目视验收。
  Use when creating, refining, or auditing editable PowerPoint (.pptx) decks.
  Skip for static Word/PDF reports (use doc-typeset) or casual chat outlines that do not need a .pptx deliverable.
---

# ppt-typeset · AI 执行手册

> **路径约定**：始终从本 `SKILL.md` 所在目录执行 `uv run scripts/...`；输入模板与输出 `.pptx` 使用绝对路径写回用户项目目录；**绝不直接覆盖未经备份的用户手改文件**。

## 1. 任务路由

| 用户意图 | 执行路径 | 按需读取 |
|---|---|---|
| 从报告/论文/笔记新建 PPT | 先按汇报时长划分逐页大纲、取舍策略与配图方案，**确认后再生成 `.pptx`** | [design_and_layout.md](references/design_and_layout.md) |
| 借用现成学校/企业 `.pptx` 模板 | 先跑 `extract_template.py` 预览素材，精选校标/底图/线稿轻借用，不硬搬杂乱装饰框 | [pptx_cn_pitfalls.md](references/pptx_cn_pitfalls.md) |
| 在用户已手改的 `.pptx` 上续改 | 先备份原稿，用 `inspect_style.py` 读取手改页的字体/字号/坐标基准，再**就地保留手改页、仅重建指定页** | [pptx_cn_pitfalls.md](references/pptx_cn_pitfalls.md#增量更新工作流) |
| 校验或渲染已有 `.pptx` | 运行 `check_pptx.py` 静态体检 + `inspect_pptx.py --sheet` 导图目视检查 | 见第 3 节 |

## 2. 核心设计铁律（反 AI 模板味 + 中文字体零回退）

1. **先聊大纲再画图**：新建 PPT 时，先依据汇报总时长（通常每页 35–55 秒）给出逐页标题、口头讲解主线、配图策略与删繁就简清单，经用户确认后再动手写脚本。
2. **克制版式，拒绝默认 AI 卡片套壳**：
   - **默认禁用**“左边一条彩色竖线 + 右侧灰底圆角框”的重复卡片堆砌；
   - 优先使用**纯白留白 + 细分隔线 + 学术三线表 + 开放编号（`01/02/03`）+ 无框顶部指标条**，让连续页面有视觉节奏变化；
   - **禁用“大方框 + 密集段落文字”伪示意图**：报告原图若文字过密或与 PPT 讲解脱节，必须按 PPT 节奏精简重绘或改用定量数据图/简洁几何示意。
3. **中文字体双字段硬规则（关键）**：
   - 在 PowerPoint OOXML 中，对所有中文及中英混排文本，**必须同时将 `a:latin` 和 `a:ea` 设为目标中文字体**（如 `Source Han Serif SC` / `Source Han Sans SC`），绝不可把 `a:latin` 留给 `Georgia`/`Arial` 导致字体栏与混排回退；
   - 纯数字、序号（`01`、`2026`、`861×`）与页码可单独使用 `Arial`（与思源黑体搭配协调）；
   - 公式上下标一律写入原生 OOXML `baseline`（使用 `scripts/ppt_kit.py` 的 `_{...}` / `^{...}` 语法），正文禁止残留 `F_P`、`C_ij`、`c_{2,0}` 等裸下划线。
4. **低字密、去 AI 腔、实用页脚**：
   - 正文用自然克制的学术/工程中文，杜绝“痛点直击、破局之道、赋能、降维打击、闭环、震撼”等套话与滥用感叹号；
   - 页脚**不要每页重复课程名或报告标题**，优先标注当前页的文献出处/数据来源，无来源页留空即可；
   - 每页内置简洁口语化的**演讲者备注（Speaker Notes）**与建议时长。

## 3. 核心执行闭环（最小命令）

```bash
# 1. （如有模板）解包模板素材并生成缩略图拼图，精选校标/底图/线稿
uv run scripts/extract_template.py /abs/template.pptx --out-dir /abs/work/tpl_assets --sheet

# 2. （如用户已手改部分页面）读取参考页的精确字体、字号与页眉坐标
uv run scripts/inspect_style.py /abs/user_edited.pptx --slides 1,2 --json /abs/work/ref_style.json

# 3. 编写/运行生成脚本（复用 scripts/ppt_kit.py 原语）产出原生可编辑 .pptx
#    示例见 examples/demo_deck.py

# 4. 静态体检：检查 a:latin/a:ea 字体一致性、裸下划线公式、单页字密、AI 套话与备注覆盖
uv run scripts/check_pptx.py /abs/out/deck.pptx --strict --report /abs/out/check.json

# 5. 视觉验收：调本机 PowerPoint（macOS）或 LibreOffice（Linux）导 PDF 并生成缩略图拼图
uv run scripts/inspect_pptx.py /abs/out/deck.pptx --out-dir /abs/out/preview --sheet
```

## 4. 按需加载进阶参考

- **叙事节奏、去 AI 版式模式、配图取舍与文案准则** → [references/design_and_layout.md](references/design_and_layout.md)
- **OOXML 字体陷阱、matplotlib 中文数学排错与增量更新细节** → [references/pptx_cn_pitfalls.md](references/pptx_cn_pitfalls.md)
- **可运行最小完整样板** → [examples/demo_deck.py](examples/demo_deck.py)

## 5. 交付硬规则

1. **绝不编造数据**：所有图表数字、实验结果与文献出处必须严格核对原报告/源码，严禁杜撰。
2. **必做双验收**：交付前必须通过 `check_pptx.py` 并**目视检查 `inspect_pptx.py --sheet` 生成的渲染拼图**（重点查字体回退、文字重叠、单字孤行换行、图内越界、封面遮罩与水印接缝），优先读低分辨率拼图控制上下文图片量，仅对疑似缺陷页放大复查。
3. **保护用户手改**：收到“已手改第 X 页”反馈时，先将用户文件备份再就地修改，确保指定保留页字节级或元素级完整不受破坏。
