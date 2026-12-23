# Contributing to `typeset-skills`

欢迎提交 Issue、模板适配反馈、新原生图形原语或跨领域评测案例。

## 开发原则

1. **双技能独立自包含**：`skills/doc-typeset/` 和 `skills/ppt-typeset/` 必须支持单独下载使用，严禁在运行时跨目录导入父目录或对方目录的文件。
2. **共享代码单源同步**：共享文件维护在 `shared/` 下，修改后运行 `python3 scripts/sync_shared.py` 同步到两个技能目录；CI 会运行 `python3 scripts/sync_shared.py --check` 防止漂移。
3. **不越权、不破坏原稿**：脚本负责确定性排版、原位编辑与可验证检查；事实核验、文献真伪和内容取舍由调用方模型负责。所有输出写入新路径，不覆盖用户原稿。

## 本地验证命令

先安装 uv、Pandoc、中文字体和 PowerPoint 或 LibreOffice Impress。Word 的跨平台验证另需 LibreOffice Writer。修改 `shared/`、`LICENSE` 或 `VERSION` 后运行 `python3 scripts/sync_shared.py`。版本号同时更新 `pyproject.toml`。用新目录保存测试输出。Windows 安装器的链接归属、解释器回退和互斥参数由 `scripts/test_install.ps1` 在临时用户目录中验证。CI 分别运行 PowerShell 7 与 Windows PowerShell 5.1。

```bash
# 1. 静态检查与共享同步检查
uvx ruff check skills/ evals/ shared/ scripts/
python3 scripts/sync_shared.py --check

# 2. 一次运行两个技能、独立安装和评测测试
uv run --no-project --with pytest --with python-pptx --with python-docx --with pillow --with pymupdf --with matplotlib --with lxml --with typst --with defusedxml --with pypandoc-binary --with pypdf --with pypdfium2 pytest .

# 可选的单独复测
python3 scripts/test_install.py
uv run --no-project --with python-pptx --with python-docx --with pillow --with pymupdf --with typst --with defusedxml python scripts/test_standalone.py
(cd skills/doc-typeset && for f in tests/run_smoke_tests.py tests/test_*.py; do uv run --no-project --with python-docx --with typst --with pymupdf --with pillow --with pypdf --with pypdfium2 --with defusedxml python "$f" || exit 1; done)

# 3. 回归基准（Suite 4）
uv run evals/benchmark.py --out /tmp/typeset-bench
```

在已安装上述依赖的 Python 环境中，`pytest`、`pytest .` 和 `pytest /path/to/typeset-skills` 都会收集两个技能、安装测试与评测。`pytest skills/` 只跑技能。各技能可单独运行 `pytest tests/`。Word 的测试也能作为独立 Python 脚本执行。请勿把提供临时目录的 `conftest.py` 当成单独用例。

## 添加新评测案例

将脱敏后的原稿、最小素材与任务说明放入 `evals/cases/`，并运行 `uv run evals/rubric_eval.py run-local --out /tmp/eval-run` 验证端到端构建，再按 [评测说明](evals/README.md) 准备独立的参评稿与盲评包。请勿提交含个人隐私或未授权版权的真实模板文件。
