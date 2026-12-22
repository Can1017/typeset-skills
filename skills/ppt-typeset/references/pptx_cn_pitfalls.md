# PowerPoint 中文排版、公式与增量更新排错手册

## 1. OOXML 中文字体双字段陷阱（最常见）

在 `python-pptx` 中，如果只设置 `run.font.name = "Arial"` 并把 `a:ea` 设为 `"Source Han Sans SC"`：
- PowerPoint 的字体下拉框默认读取 `a:latin`，界面上看起来整页都是 `Arial` / `Georgia`；
- 中英混排段落或数字标点极易触发字体回退，导致字重和基线不统一。

**正确做法（已封装在 `scripts/ppt_kit.py`）**：
- 中文标题与眉标：`a:latin`、`a:ea` 均写入 `"Source Han Serif SC"`（或用户指定衬线体）；
- 中文正文、子标题、混排术语：`a:latin`、`a:ea` 均写入 `"Source Han Sans SC"`（或用户指定无衬线体）；
- 仅在纯数字、序号（`01`、`2026`、`861×`）与页码上使用 `font_mode="num"`（`a:latin="Arial"`）。
- 交付前运行 `uv run scripts/check_pptx.py deck.pptx --strict`，会自动检出所有 `CJK_LATIN_MISMATCH` 与禁用回退字体。

## 2. 模板素材轻借用与图像净化

从学校或企业官方 `.pptx` 模板借用视觉元素时，不要硬搬其花哨内页框，而是用 `extract_template.py --sheet` 预览素材后精选校标、封面摄影图与线描元素：
- **封面摄影图**：用 `ppt_kit.composite_cover_scrim()` 裁成 16:9 并叠加左深右浅渐变遮罩，保证白色大标题高对比度；
- **底边线稿/建筑水印**：若原 PNG 带有半透明浅灰矩形底边，用 `ppt_kit.clean_watermark_alpha()` 扣除底噪并平滑淡出上边缘，彻底消除横条接缝；
- **白底线描/校标**：用 `ppt_kit.crop_white_bg()` 去白底并紧裁边缘。

## 3. Matplotlib 中文与数学公式排错

- **字体注册**：macOS `/Library/Fonts/SourceHan*.otf` 与 Linux Noto CJK 需经 `fm.fontManager.addfont()` 注册（见 `ppt_kit.configure_matplotlib_cjk()`），否则会回退到缺字形字体。
- **禁止直接手写 Unicode 上下标**：如 `²`、`⁴`、`ℓ`、`₁`、`−` 在部分黑体中缺字会渲染成豆腐块；在 `matplotlib` 中一律改用 STIX mathtext（`$2^{-24}$`、`$2^\ell$`、`$r_1$`）。
- **不支持 `\pmod`**：`matplotlib` 内置 mathtext 解析器不识别 `\pmod p`，改写为 `(\mathrm{mod}\ p)`。

## 4. 增量更新工作流（保护用户手工编辑）

当用户反馈“我手动修改了第 1、2 页，后续页请参考第 2 页的字体和位置调整”时：

1. **先备份原文件**到临时/工作目录，绝不在无备份情况下覆写用户手改稿；
2. **反推参考样式**：
   ```bash
   uv run scripts/inspect_style.py /abs/user.pptx --slides 1,2 --json /abs/ref_style.json
   ```
   核对参考页的 `a:latin` / `a:ea`、字号、粗细与页眉 `x, y` 坐标；
3. **就地加载与局部重建**：
   用 `Presentation(backup_path)` 加载原稿，完全不动保留页（如 `prs.slides[0]`），对微调页仅删除/修改指定元素，对需要重建的后续页调用 `ppt_kit.clear_slide_shapes(slide)` 后按新规范写入；
4. **双验收**：运行 `check_pptx.py --strict` 与 `inspect_pptx.py --sheet`，确认保留页完好且全套页面风格一致。
