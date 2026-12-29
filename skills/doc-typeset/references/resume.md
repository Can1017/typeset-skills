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

## 内容撰写与润色规范

### 1. 去 AI 味与排版口径统一

- **禁用空泛套话与黑话**：避免使用“底座、赋能、抓手、闭环、颗粒度、降本增效、深度融合、显著提升”等词汇。
- **坚持工程陈述结构**：按“问题/约束 → 具体机制/改动 → 可复现结果”组织句子；不要写入缺乏上下文的内部测试计数（例如“通过 3,000+ 项单测”“5/5 通过”）或未解释的内部实验代号。
- **行内加粗口径统一**：除每条开头的短标题（`**模块名：**`）外，正文行内加粗仅用于最核心的量化指标（如 `**246 → 85 ms**`、`**12.9%**`）；避免有的条目只加粗数字、另一条却孤立加粗单个算法或框架名词。
- **单页留白与控页**：默认以 1 页 A4 为原则，控页优先落在 `normal` 或 `gentle`（轻度），避免内容过满掉入 `compact`；渲染后目视检查每条结尾，消除 1–4 字的孤立尾行。

### 2. 细节粒度：机制层表达 vs. 代码字面量

- **保留行业通用语汇**：标准协议、主流组件、经典算法与通用配置名（如 `SSE`、`Redis Lua`、`SQLite FTS5`、`MCP`、`http.Transport`）可直接写，面试官无需阅读源码即可理解。
- **抽象项目私有标识**：避免把内部脚本文件名、私有函数名、特定日志字面量直接搬进简历（例如将“修复 `foo.py` 遮蔽标准库”抽象为“修复临时脚本命名与标准库模块冲突导致的双重执行缺陷”），既提升表达抽象度，也将具体代码细节留作面试追问时的展开素材。

### 3. 二次开发项目与局限性的表达原则

- **诚实定界，不做纯补丁流水账**：
  - 在 `项目简介` 用 1 句话点明所基于的开源基线及其核心架构，绝不把上游 Star 数、原生能力或已有指标写成个人成果。
  - 正文分点采用“原有机制语境 → 发现的瓶颈/缺陷 → 个人设计与改造 → 可验证效果”的融合写法：既避免单独拆一条只复述上游设计（易被质疑凑字数），也避免通篇写成零散修 bug 清单（看不出系统全局观）。
  - 若项目是在原型/开源骨架上做了贯穿核心链路的重构与生产级补齐（而非局部插件式修改），可按系统模块组织分点，并在面试中如实说明演进边界、重点展开个人主导改造与压测验证部分。
- **把场景局限升维为工程边界**：
  - 量化结果只保留当前主干可复现的正向核心指标，不混入已撤回方案、历史实验分支数字或自损式下跌百分比。
  - 当项目在更广场景存在局限时，不回避也不写成负面收尾，而是提炼为适用场景与成本权衡结论（说明通过对照实验识别了关键制约因素与收益边界，并据此收敛策略或探索改进），既体现工程判断力，也为面试留出深度讨论入口。

### 4. 其余板块写法与交付自检

- **页眉与教育/奖项**：页眉精简为姓名 + 电话 + 邮箱（可选右上角证件照）；教育背景按时间倒序，GPA/排名/英语紧凑同行展示；奖项按含金量分行并右对齐年份（`### 奖项名 | 年份`）。
- **专业技能**：按岗位能力维度分 4–5 条写通用迁移能力，不与上方项目技术栈机械重复，也不必为凑行数单列基础编程语言。
- **交付前自检**：确认 1 页轻度控页（`normal`/`gentle`）、0 告警、0 孤立尾行、链接可点击、行内加粗口径一致、所有数字均可溯源且能在面试中讲清实验口径。
