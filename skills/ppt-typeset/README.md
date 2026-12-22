# ppt-typeset

> 本技能隶属于 [typeset-skills](../../README.md) 仓库，可独立下载使用，也可与姊妹技能 [doc-typeset](../doc-typeset/README.md) 一同安装。

面向中文与中英双语的 **可编辑 PPT（`.pptx`）制作与验收工具**：用代码构建原生可编辑、低字密、无 AI 模板味的学术/技术演示文稿，配套模板素材抽取、用户手改样式反推、OOXML 字体/排版体检与 PowerPoint / LibreOffice 视觉渲染验收闭环。

---

## 核心特性

- **杜绝中文字体回退**：底层原语库 `scripts/ppt_kit.py` 自动同步写入 OOXML `a:latin` 与 `a:ea`，解决 PowerPoint 中思源宋体 / 思源黑体回退为 Georgia / Arial 的常见陷阱。
- **反 AI 模板味版式库**：默认摒弃“左彩色竖线 + 灰底圆角框”堆砌，内置开放留白、细分隔线、学术三线表、无框编号条目、顶部指标条与原生上下标（`_{sub}` / `^{sup}`）。
- **模板素材轻借用**：`extract_template.py` 一键解包现有校内/企业 `.pptx` 模板的媒体文件并拼图预览，支持自动白底透明化、水印去灰边与封面渐变遮罩合成。
- **保留用户手改的增量修订**：`inspect_style.py` 可直接读取用户手动微调后的页面 XML（字体、字号、坐标、配色），配合就地更新模式保留手改页不动、仅同步修订后续页面。
- **双保险质量验收**：
  - `check_pptx.py`：静态审计 `a:latin`/`a:ea` 字体一致性、裸下划线公式、单页字数密度、占位符残留、常见 AI 套话与演讲者备注；
  - `inspect_pptx.py`：调用 macOS 本机 **Microsoft PowerPoint** 或跨平台 **LibreOffice** 导出 PDF，并自动拼接低分辨率缩略图网格供目视复核。

---

## 快速开始

依赖 [uv](https://docs.astral.sh/uv/)（自动按脚本头管理 `python-pptx`、`matplotlib`、`pillow`、`pymupdf` 依赖）；视觉渲染验收在 macOS 优先使用本机 **Microsoft PowerPoint**，Linux/无 Office 环境自动回退至 **LibreOffice**。

```bash
# 1. 试跑内置 3 页学术演示样板并完成体检与渲染预览
cd skills/ppt-typeset
uv run examples/demo_deck.py -o out/demo.pptx
uv run scripts/check_pptx.py out/demo.pptx --strict
uv run scripts/inspect_pptx.py out/demo.pptx --out-dir out/preview --sheet

# 2. 单独安装本技能为 AI Agent Skill（重启会话后调用 /ppt-typeset）
bash ../../install.sh ppt-typeset
# 或使用 skills CLI 单独拉取：
# npx skills add Can1017/typeset-skills --skill ppt-typeset
```

---

## 工具清单

| 文件 | 作用 |
|---|---|
| [SKILL.md](SKILL.md) | AI 执行手册：大纲前置确认、反 AI 版式铁律、执行闭环与交付规范 |
| `scripts/ppt_kit.py` | 可复用 Python 排版原语库（双字段字体、原生上下标、三线表、开放编号、图像净化、matplotlib 中文字体配置） |
| `scripts/extract_template.py` | 解包外部 `.pptx` 模板素材、输出拼图并支持白底透明/水印去灰边处理 |
| `scripts/inspect_style.py` | 读取已有 `.pptx` 指定页的 XML 字体、字号、颜色与精确坐标（支持导出 JSON） |
| `scripts/check_pptx.py` | `.pptx` 静态体检器（字体双字段一致性、禁用字体、裸下划线公式、字密、占位符、AI 腔、演讲者备注） |
| `scripts/inspect_pptx.py` | 调用 PowerPoint / LibreOffice 导出 PDF 并渲染逐页 PNG 与缩略图拼图 |
| [references/design_and_layout.md](references/design_and_layout.md) | 演示文稿叙事节奏、开放式版式选型与中文去 AI 腔规范 |
| [references/pptx_cn_pitfalls.md](references/pptx_cn_pitfalls.md) | PowerPoint 中文字体、matplotlib 数学公式与增量修订排错手册 |
