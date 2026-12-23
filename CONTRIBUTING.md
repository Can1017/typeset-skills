# Contributing to `typeset-skills`

欢迎提交 Issue、模板适配反馈、新原生图形原语或跨领域评测案例。

## 开发原则

1. **双技能独立自包含**：`skills/doc-typeset/` 和 `skills/ppt-typeset/` 必须支持单独下载使用，严禁在运行时跨目录导入父目录或对方目录的文件。
2. **共享代码单源同步**：共享文件维护在 `shared/` 下，修改后运行 `python3 scripts/sync_shared.py` 同步到两个技能目录；CI 会运行 `python3 scripts/sync_shared.py --check` 防止漂移。
3. **不越权、不破坏原稿**：脚本负责确定性排版、原位编辑与可验证检查；事实核验、文献真伪和内容取舍由调用方模型负责。所有输出写入新路径，不覆盖用户原稿。

## 本地验证命令

```bash
# 1. 静态检查与共享同步检查
uvx ruff check skills/ evals/ shared/ scripts/
python3 scripts/sync_shared.py --check

# 2. 双技能测试与孤立单包沙箱测试
uv run --with pytest --with python-pptx --with python-docx --with pillow --with pymupdf --with matplotlib --with lxml pytest -q skills/ppt-typeset/tests evals
python3 scripts/test_standalone.py

# 3. 回归基准（Suite 3）
uv run evals/benchmark.py --out /tmp/typeset-bench
```

## 添加新评测案例

将脱敏后的原稿、最小素材与任务说明放入 `evals/cases/`，并运行 `uv run evals/rubric_eval.py run-local --out /tmp/eval-run` 验证端到端构建与客观指标采集。请勿提交含个人隐私或未授权版权的真实模板文件。
