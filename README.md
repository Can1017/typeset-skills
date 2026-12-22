# typeset-skills

面向中文与中英双语的 **AI Agent 排版技能合集**，包含两个彼此独立、可**单独下载与安装**的专业技能：

| Skill | 定位与适用场景 | 交付成品 | 核心质量闭环 | 独立文档 |
|---|---|---|---|---|
| **`doc-typeset`** | 报告、论文、讲义、试卷、方案撰写与排版；范文版式借用与 DOCX 表单填充 | Markdown · **PDF** · **Word (DOCX)** | `check_draft.py` → `build_doc.py` → `inspect_pdf.py --sheet` | [doc-typeset/README.md](skills/doc-typeset/README.md) · [SKILL.md](skills/doc-typeset/SKILL.md) |
| **`ppt-typeset`** | 课程汇报、学术答辩与技术分享 PPT 规划、制作、文档导入、母版继承、原生图表与保留页修订 | 原生可编辑 **PowerPoint (.pptx)** | `check_pptx.py` → `inspect_pptx.py --sheet`（支持本机 PowerPoint / LibreOffice） | [ppt-typeset/README.md](skills/ppt-typeset/README.md) · [SKILL.md](skills/ppt-typeset/SKILL.md) |

> 原 `cn-doc-typeset` 仓库已升级重组为多 Skill 仓库 `typeset-skills`，原文档排版技能完整迁入 `skills/doc-typeset/` 并保持全部功能与测试兼容，新增独立 PPT 制作技能 `skills/ppt-typeset/`。

---

## 仓库结构

```text
typeset-skills/
├── README.md
├── install.sh                 # 支持全量安装或单技能安装（all | doc-typeset | ppt-typeset）
└── skills/
    ├── doc-typeset/           # 独立文档排版技能（PDF / DOCX / 模板 / 填表）
    │   ├── SKILL.md
    │   ├── README.md
    │   ├── scripts/
    │   ├── references/
    │   ├── docs/
    │   ├── examples/
    │   └── tests/
    └── ppt-typeset/           # 独立 PPT 制作与验收技能（.pptx）
        ├── SKILL.md
        ├── README.md
        ├── scripts/
        ├── references/
        ├── examples/
        └── tests/
```

---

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

# 安装全部技能
bash install.sh all

# 或仅安装其中某一个
bash install.sh doc-typeset
bash install.sh ppt-typeset
```

### 方式三：Git Sparse Checkout 仅拉取单个技能目录

```bash
# 示例：只下载 skills/ppt-typeset
git clone --filter=blob:none --no-checkout https://github.com/Can1017/typeset-skills.git
cd typeset-skills
git sparse-checkout set skills/ppt-typeset install.sh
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

- **文档排版（`doc-typeset`）**：[完整使用说明](skills/doc-typeset/README.md) · [样张与实渲染预览](skills/doc-typeset/docs/examples.md) · [模板与表单指南](skills/doc-typeset/references/template_workflow.md)
- **PPT 制作（`ppt-typeset`）**：[使用说明和 PowerPoint 实测图](skills/ppt-typeset/README.md) · [套版与局部修订](skills/ppt-typeset/references/workflows.md) · [版式与去 AI 味指南](skills/ppt-typeset/references/design_and_layout.md) · [PowerPoint 中文排错与增量修订手册](skills/ppt-typeset/references/pptx_cn_pitfalls.md)

## 分工与回归评测

两个技能均可单独安装。脚本处理本地转换、可编辑结构、版式、引用定位与一致性提示。模型依据用户目标判断内容取舍、文献真实性、论证和作者语气。公开技能的做法用于设计与对照，默认运行不调用外部评测仓库。

- [Word 修订和读者审阅](skills/doc-typeset/references/revisions.md)
- [PPT 公式、图表与多版式](skills/ppt-typeset/README.md)
- [自动对照与匿名读者评测](evals/README.md)。在仓库根目录运行 `uv run evals/benchmark.py --out out/benchmark`，使用新输出目录。
