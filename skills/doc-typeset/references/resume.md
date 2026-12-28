# 简历排版指南（`preset: resume`）

`doc-typeset` 内置针对中文与中英双语程序员/技术岗优化的简历预设 `preset: resume`，默认使用 **Typst** 输出紧凑、ATS 友好、链接可点击的 A4 单页 PDF，并同步输出可编辑 Word（DOCX）。

## 3 套内置版式（`resume_style`）

| 样式 | 风格参考 | 视觉特征 | 适用场景 |
|---|---|---|---|
| `classic` | `Jake's Resume` / `chicv` / `OrangeX4` | 左对齐姓名 + 精简联系方式（可选右上角证件照 `20mm × 27mm`）、纯黑高对比全宽细横线、无底色等宽代码 | 传统软件工程、AI 应用开发实习、极简 ATS 优先 |
| `modern` | `Chinese-resume-template-work` / `RenderCV` | 简洁 2–3 行左对齐页眉（姓名 + 意向、联系方式、可选状态）+ 可选右上角证件照（`20mm × 27mm`）、浅蓝（`#3182CE`）或纯黑全宽底线（无前置竖线）、舒展行距、无底框行内代码 | 国内大厂 AI 应用 / 后端 / 全栈开发实习 |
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
# age: 22岁                # 可选：年龄（显示于电话、邮箱后）
# contact_labels: true    # 可选：设为 true 为电话/邮箱加上“联系电话：”“邮箱：”前缀
# birthday: 2005.03       # 可选：出生年月（显示于页眉第三行）
# wechat: wx_id           # 可选：微信号（显示于页眉第三行）
# theme: black            # 可选：设为 black 切换纯黑白配色
# accent_color: "#3182CE" # 可选：自定义 6 位十六进制强调色
# code_chips: false       # 可选：设为 true 为行内反引号技术词加浅灰圆角底块
# photo: avatar.jpg       # 可选：相对原稿路径或绝对路径的证件照（20mm × 27mm 圆角裁切）
---
```

> 留空的联系字段会自动跳过。未显式指定 `font_pack` 时，`classic`/`modern` 默认使用 `modern` 字体方案（思源黑体 + Inter/Helvetica），`editorial` 默认使用 `editorial` 方案（思源宋体/Charter + 思源黑体）。未显式指定 `theme` 时，`classic` 默认 `black`，`modern`/`editorial` 默认 `slate`（如需全黑，可设 `theme: black` 或传 `--theme black`）。

## 正文写法约定

1. **一级标题 `# 章节`**：渲染为简历大模块（如 `教育背景`、`核心项目`、`实习经历`、`专业技能`）。
2. **二级标题 `## 标题 | 副标题 | 时间`**：按顶层 `|`（或全角 `｜`）自动切分：
   - 三段式 `## 项目名 | 角色 · [GitHub](https://...) | 2026.07 – 至今`：左侧加粗标题 + 浅灰副标题（无竖线分隔；在 `# 教育背景` 章节内多条三段式记录会自动按最长学校名对齐第二列），右侧等宽数字（tabular nums）日期右对齐。
   - 两段式 `## 公司名 | 2025.06 – 2025.09`：左侧标题，右侧日期右对齐。
   - 一段式 `## 小标题`：保留普通二级标题样式。
3. **三级标题 `### 左侧内容 | 右侧时间`**：适合 `# 荣誉奖项` 等紧凑条目，渲染为左对齐正文 + 右对齐年份（无年份时可写 `### 国家励志奖学金 |`）。
4. **条目元信息行**：紧跟在 `##` 后的独立斜体行（如 `*技术栈：Python, LangGraph, FastAPI*`）会自动渲染为正体深灰技术栈副行，避免中文伪斜体影响清晰度。
5. **行内代码 `` `LangGraph` ``**：默认渲染为干净无底框等宽字体；如需浅灰圆角底块高亮技术词，可在 YAML 设 `code_chips: true`。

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
