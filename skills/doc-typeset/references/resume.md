# 简历排版指南（`preset: resume`）

`doc-typeset` 内置针对中文与中英双语程序员/技术岗优化的简历预设 `preset: resume`，默认使用 **Typst** 输出紧凑、ATS 友好、链接可点击的 A4 单页 PDF，并同步输出可编辑 Word（DOCX）。

## 3 套内置版式（`resume_style`）

| 样式 | 风格参考 | 视觉特征 | 适用场景 |
|---|---|---|---|
| `classic` | `Jake's Resume` / `chicv` / `OrangeX4` | 居中页眉、纯黑高对比全宽细横线、无底色等宽代码标签 | 传统软件工程、外企海投、极简 ATS 优先 |
| `modern` | `RenderCV` / `ModernCV` | 左对齐页眉、浅蓝（`#3182CE`）加粗标题 + 全宽浅蓝底线（无前置竖线）、舒展行距与微浅技术标签 | 国内大厂 AI 应用 / 后端 / 全栈开发实习 |
| `editorial` | `golixp` / 瑞士双栏网格 | 双栏分离页眉、左侧 `26mm` 章节锚点栏 + 右侧内容栏、墨绿（`#135548`）短标线 | 追求高辨识度与杂志感设计、研究/产品工程向 |

## YAML 头部字段

```yaml
---
preset: resume
resume_style: modern      # classic | modern | editorial
name: 林知行
role: AI 应用开发实习生
phone: 138-0000-2026
email: zhixing.lin@example.edu.cn
github: github.com/zhixing-lin
website: zhixing.dev
linkedin: linkedin.com/in/zhixing-lin
location: 北京 / 上海
availability: 可实习 4–6 个月 · 每周到岗 5 天
# accent_color: "#1E3A5F" # 可选：自定义 6 位十六进制强调色
# photo: avatar.jpg       # 可选：相对原稿路径或绝对路径的证件照（22mm × 29mm 圆角裁切）
---
```

> 留空的联系字段会自动跳过。未显式指定 `font_pack` 时，`classic`/`modern` 默认使用 `modern` 字体方案（思源黑体 + Inter/Helvetica），`editorial` 默认使用 `editorial` 方案（思源宋体/Charter + 思源黑体）。未显式指定 `theme` 时，`classic` 默认 `black`，`modern`/`editorial` 默认 `slate`。

## 正文写法约定

1. **一级标题 `# 章节`**：渲染为简历大模块（如 `教育背景`、`核心项目`、`实习经历`、`专业技能`）。
2. **二级标题 `## 标题 | 副标题 | 时间`**：按顶层 `|`（或全角 `｜`）自动切分：
   - 三段式 `## 项目名 | 角色 · [GitHub](https://...) | 2026.07 – 至今`：左侧加粗标题 + 浅灰副标题，右侧等宽数字（tabular nums）日期右对齐。
   - 两段式 `## 公司名 | 2025.06 – 2025.09`：左侧标题，右侧日期右对齐。
   - 一段式 `## 小标题`：保留普通二级标题样式。
3. **条目元信息行**：紧跟在 `##` 后的独立斜体行（如 `*技术栈：Python, LangGraph, FastAPI*`）会自动渲染为正体浅灰技术栈副行，避免中文伪斜体影响清晰度。
4. **行内代码 `` `LangGraph` ``**：在 `modern` / `editorial` 样式下渲染为极浅圆角标签；在 `classic` 下渲染为干净无底色等宽字体。

## 常用命令

```bash
# 直接生成现代风格简历 PDF + DOCX
uv run scripts/build_doc.py examples/resume_ai_intern.md -o out/resume

# 指定瑞士双栏网格样式，并严格控制 1 页 A4（略超页时自动按 normal -> gentle -> compact 收紧）
uv run scripts/build_doc.py examples/resume_ai_intern.md --preset resume --resume-style editorial \
  --balance --target-pages 1 --strict-pages --format pdf -o out/resume-editorial

# 一键生成三套简历版式横向对照预览图
uv run scripts/build_doc.py examples/resume_ai_intern.md --preset resume \
  --compare style:classic,style:modern,style:editorial --preview out/resume-compare.png

# 交付前审计（检查文字提取、链接、中文行首尾标点与页数）
uv run scripts/inspect_pdf.py out/resume.pdf --zh-lines --report out/check.json --out-dir out/previews
```
