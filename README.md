# typeset-skills

面向中文与中英双语的 **AI Agent 排版与汇报技能合集**——交付**印刷级 PDF**、**可编辑 Word（DOCX）**与**原生可编辑 PowerPoint（PPTX）**，全链路内置本机 Office / Typst 实渲验收与跨格式一致性核对。包含两个彼此独立、可**单独下载与安装**的专业技能：

| Skill | 定位与适用场景 | 交付成品 | 核心质量闭环 | 独立文档 |
|---|---|---|---|---|
| **`doc-typeset`** | 报告、论文、讲义、试卷、方案与**个人简历（`preset: resume`）**撰写与排版；范文版式借用、Word 原生修订批注读写与表单填充 | Markdown · **PDF** · **Word (DOCX)** | `check_draft.py` → `build_doc.py`（自动 Mermaid 转图）→ `office_check.py` → `inspect_pdf.py --sheet --zh-lines` | [doc-typeset/README.md](skills/doc-typeset/README.md) · [SKILL.md](skills/doc-typeset/SKILL.md) |
| **`ppt-typeset`** | 课程汇报、学术答辩与技术分享 PPT 制作、母版继承、SVG 原生矢量编译、保留页修订与多稿合并 | 原生可编辑 **PowerPoint (.pptx)** | `check_pptx.py` → `inspect_pptx.py --sheet`（本机 PowerPoint / LibreOffice 实渲、避头尾与字体回退审计） | [ppt-typeset/README.md](skills/ppt-typeset/README.md) · [SKILL.md](skills/ppt-typeset/SKILL.md) |

---

## 从一句需求开始

文档和 PPT 都可以用日常语言指定风格，或说明要沿用哪份模板。新做或改版时，若还没有风格方向，助手会先问一次。说「你来定」或「按默认」即可直接得到一版适合场景的均衡稿。一次委托两个成品也只问一次，只有需要比较时才试排多版。

## 实渲染效果一览

### `ppt-typeset` · 本机 Microsoft PowerPoint 实渲（6 套色板 · 开放 KPI · 时间轴 · `svg2pptx` 原生矢量 · 三线表与帕累托图）

> 可运行完整复现脚本：[skills/ppt-typeset/examples/showcase_deck.py](skills/ppt-typeset/examples/showcase_deck.py)（全稿 100% 原生可编辑，含 6 套内置命名色板与 `svg2pptx` 矢量形状编译）

[![ppt-typeset 六页多风格专题汇报实渲画廊](docs/previews/ppt_flagship_showcase.jpg)](docs/previews/ppt_flagship_showcase.jpg)

### `doc-typeset` · Typst 印刷级 PDF & 同步 Word（公式 · 架构图 · 双联图 · 三线表 · 代码高亮 · 无框提示块）

[![doc-typeset 四页技术白皮书实渲画廊](docs/previews/doc_flagship_showcase.jpg)](docs/previews/doc_flagship_showcase.jpg)

<details>
<summary>查看更多文体与模板实渲对比（食堂试点命名版式 · 讲义 · 四种提示块 · 校刊范文）</summary>

- [研究短文、校刊范文与审批简报对照](skills/doc-typeset/docs/examples.md#同一份数据两种写作任务) · [Word 自定义样式](skills/doc-typeset/references/template_workflow.md#word-模板角色映射) · [PowerPoint 命名版式和模板映射](skills/ppt-typeset/references/workflows.md#从真实版式开始)

![两分钟食堂试点汇报，使用关键指标、数据对照和结论三个命名版式](skills/ppt-typeset/docs/layouts.jpg)

| 内置讲义版（`editorial` + `surface` 无框提示块） | 四种印刷级提示块实渲对比（`surface` / `hanging` / `rule` / `frame`） |
|:---:|:---:|
| [![doc-typeset 讲义首页](skills/doc-typeset/docs/previews/lesson.png)](skills/doc-typeset/docs/previews/lesson.png) | [![doc-typeset 提示块实渲对比](skills/doc-typeset/docs/previews/callouts.png)](skills/doc-typeset/docs/previews/callouts.png) |

</details>

---

## 为什么选择 `typeset-skills`

- **专攻中文与中英双语硬核排错**：同步写入 OOXML `a:latin == a:ea` 与主题字体（`set_theme_fonts`），开启东亚避头尾断行（`eaLnBrk="1"`），自动检测渲染层中文行首/行尾标点（`CJK_LINE_PUNCT` / `--zh-lines`）与静默字体替换（`FONT_SUBSTITUTION`）。
- **可编辑的演示文稿**：原生 PowerPoint 图表与内嵌 Excel 工作簿、学术三线表、Office Math 公式，支持 `svg2pptx.py` 将规范 SVG 架构/流程图直接编译为可点击修改的原生 DrawingML 形状，支持 `.svg`/`.pdf`/`.webp` 300 DPI 自动光栅化。
- **真正面向多人协作与增量修改**：`revise.py` 原位改字/换图/改备注并逐字节校验未改页零漂移；`manage_slides.py` 支持调序、删页、克隆、清理孤立媒体与**多份 PPT 完整合稿**；`revise_docx.py` 支持写入及 `--inspect` 只读提取 Word 原生修订与批注锚点。
- **一次配置，跨项目复用**：支持 `~/.config/typeset-skills/config.yaml` 与项目根目录 `.typeset.yaml`（`doc:` / `ppt:` 段）持久化默认色板、字体方案与预设；`ppt-typeset` 内置 6 套命名色板（`crimson` / `swiss_slate` / `deep_navy` / `forest_jade` / `warm_paper` / `charcoal_amber`），`doc-typeset` 支持本机 `mmdc` 自动 Mermaid 转图。

> 原 `cn-doc-typeset` 仓库已升级重组为多 Skill 仓库 `typeset-skills`，原文档排版技能完整迁入 `skills/doc-typeset/` 并保持全部功能与测试兼容，新增独立 PPT 制作技能 `skills/ppt-typeset/`。

---

## 仓库结构

```text
typeset-skills/
├── README.md
├── LICENSE / VERSION / CHANGELOG.md / CONTRIBUTING.md / pyproject.toml
├── install.sh                 # macOS / Linux 安装、升级、体检与卸载（all | doc-typeset | ppt-typeset）
├── install.ps1                # Windows PowerShell 5.1 / 7 安装器（Junction 安全校验与 Python 回退）
├── shared/                    # 跨技能共享模块单源（doctor.py / new_outputs.py / unit_breaks.py 等）
├── scripts/                   # 同步校验（sync_shared.py）、孤立运行测试与安装器回归测试
├── evals/                     # Suite 4 自动回归（benchmark.py）与模型无关盲评框架（rubric_eval.py）
└── skills/
    ├── doc-typeset/           # 独立文档排版技能（PDF / DOCX / 模板 / 填表，自带 LICENSE & VERSION）
    │   ├── SKILL.md
    │   ├── README.md
    │   ├── scripts/
    │   ├── references/
    │   ├── docs/
    │   ├── examples/
    │   └── tests/
    └── ppt-typeset/           # 独立 PPT 制作与验收技能（.pptx，自带 LICENSE & VERSION）
        ├── SKILL.md
        ├── README.md
        ├── scripts/
        ├── references/
        ├── examples/
        └── tests/
```

---

## 参考文献、数据表达和原生编辑

- [手写编号、本地 CSL 与中英文参考文献](skills/doc-typeset/references/bibliography.md)
- [按需要安排数据和图表](skills/ppt-typeset/README.md#按需要安排数据和图表) · [按对象 ID 改组合、表格和图表](skills/ppt-typeset/references/native_and_data.md)

## 有现成模板时

- [Word 模板预检、双语摘要与多节布局](skills/doc-typeset/references/template_workflow.md#多节与双语) · [保留原表填写空白格](skills/doc-typeset/references/template_workflow.md#空白格)
- [PowerPoint 示例页装饰、图组与关键数字](skills/ppt-typeset/references/workflows.md#图片和示例页)
- [与个人开发者技能做同题实测](evals/README.md#开发者技能对照)

## 使用前

当前开发版为 `1.0.0-rc.3`，尚未发布正式版。每个技能都自带 [版本号](VERSION)、许可证和诊断脚本。初次运行需要安装依赖。请在新的输出路径创建成品，保留原稿与手改版。`doctor.py` 用于发现环境缺项，实际渲染请按各技能的交付流程执行。

- Word 严格控制页数可用 `--balance --target-pages 2 --strict-pages`。要求同版时明确选择 Word 或 LibreOffice 导出。
- PPT 陌生模板先用 `--template` 试排，正式稿可以加 `--verify-render`。局部改数加 `--strict-impact`，需要关联其他页时用 `--impact-pages`。阻断后可以沿用原定的输出路径。仅在需要保存诊断时加 `--impact-report out/review.json`。
- 发布检查涵盖结构、人工核对、Office 渲染与盲评。只有同题证据可比较，回归通过率不表示审美高低。

## 安装方式（支持按需单独下载）

### 方式一：使用 `skills` CLI 单独安装指定技能（推荐）

无需手动克隆整个仓库，只下载你需要的那个 Skill：

```bash
# 仅安装文档排版技能（PDF / Word）
npx skills add Can1017/typeset-skills --skill doc-typeset

# 仅安装 PPT 制作技能（.pptx）
npx skills add Can1017/typeset-skills --skill ppt-typeset
```

### 方式二：克隆仓库并按需软链到本地 Agent

支持自动识别并软链到 Antigravity（`~/.gemini/config/skills`）、Claude Code、Codex、Cursor 与 `.agents`：

```bash
git clone https://github.com/Can1017/typeset-skills.git
cd typeset-skills

# macOS / Linux：安装全部或单个技能、后续升级、环境体检或卸载
bash install.sh all
bash install.sh doc-typeset        # 仅安装文档排版技能
bash install.sh ppt-typeset        # 仅安装 PPT 制作技能
bash install.sh --update           # 拉取最新更新并刷新软链
bash install.sh --doctor           # 一键检查 uv / pandoc / 中文字体 / Office 环境
bash install.sh --uninstall all    # 仅移除指向本仓库的软链

# Windows (PowerShell)
powershell -ExecutionPolicy Bypass -File .\install.ps1 all
powershell -ExecutionPolicy Bypass -File .\install.ps1 ppt-typeset -Doctor
powershell -ExecutionPolicy Bypass -File .\install.ps1 ppt-typeset -Uninstall
```

更新、卸载和环境诊断每次只选一项。Windows 会依次尝试可用的 `python`、`py -3` 和 `uv`，跳过 Microsoft Store 的 Python 占位别名。卸载只会移除指回本仓库的链接。`--force` 或 `-Force` 可以替换其他链接，遇到真实目录会保留并报错。

### 方式三：Git Sparse Checkout 仅拉取单个技能目录

```bash
# 示例：只下载 skills/ppt-typeset
git clone --filter=blob:none --no-checkout https://github.com/Can1017/typeset-skills.git
cd typeset-skills
git sparse-checkout set skills/ppt-typeset
git checkout
bash install.sh ppt-typeset
```

---

## 依赖说明

两个技能均通过 [uv](https://docs.astral.sh/uv/) 自动管理 Python 依赖：

- **`doc-typeset`**：需安装 `uv` 与 [Pandoc](https://pandoc.org/installing.html)（Linux 建议预装 `fonts-noto-cjk` 与 `fonts-stix`）。
- **`ppt-typeset`**：需安装 `uv`；视觉渲染验收在 macOS 优先调用本机 **Microsoft PowerPoint**，Linux 或无 Office 环境自动回退至 **LibreOffice**。

---

## 效果示例与进阶文档

- **文档排版（`doc-typeset`）**：[完整使用说明](skills/doc-typeset/README.md) · [简历排版指南](skills/doc-typeset/references/resume.md) · [样张与实渲染预览](skills/doc-typeset/docs/examples.md) · [模板与表单指南](skills/doc-typeset/references/template_workflow.md)
- **PPT 制作（`ppt-typeset`）**：[使用说明和 PowerPoint 实测图](skills/ppt-typeset/README.md) · [套版与局部修订](skills/ppt-typeset/references/workflows.md) · [版式与去 AI 味指南](skills/ppt-typeset/references/design_and_layout.md) · [PowerPoint 中文排错与增量修订手册](skills/ppt-typeset/references/pptx_cn_pitfalls.md)

## 分工与回归评测

两个技能均可单独安装。脚本处理本地转换、可编辑结构、版式、引用定位与一致性提示。模型依据用户目标判断内容取舍、文献真实性、论证和作者语气。公开技能的做法用于设计与对照，默认运行不调用外部评测仓库。

- [Word 修订和读者审阅](skills/doc-typeset/references/revisions.md)
- [PPT 公式、图表与多版式](skills/ppt-typeset/README.md)
- [自动对照与匿名读者评测](evals/README.md)：
  - 确定性回归（Suite 4，38 项）：`uv run evals/benchmark.py --out out/benchmark`
  - 跨领域难例与模型无关 Rubric 评测包：`uv run evals/rubric_eval.py run-local --out out/local` 后运行 `uv run evals/rubric_eval.py prepare ...`
- **开源协议**：[MIT License](LICENSE) · 变更记录见 [CHANGELOG.md](CHANGELOG.md) · 贡献说明见 [CONTRIBUTING.md](CONTRIBUTING.md)
