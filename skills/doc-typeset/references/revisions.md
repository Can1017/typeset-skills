# Word 审阅与写作分工

## 确认任务边界

只要求排版时，保留原文、数字、公式和观点。若用户提出审阅、润色或改写，模型结合受众和上下文判断哪些话要改。脚本只处理本地文件和可机械验证的条件。引用能定位、数字能对齐、结构有效，这三项都不能证明来源真实。文献真伪、来源权威性、结论是否受证据支持，由模型按任务要求另行查证，不要自动上传原稿。

## 让读者从成稿找到答案

1. 模型根据任务拟出实际读者最可能提出的三到五个问题。示例包括「作者希望我做哪个决定」「结论只适用于哪些样本」「能否复算这个数字」。
2. 暂时只看成稿，逐题记录答案和所在段落。发现需要聊天记录补足的背景，补到最靠近该结论的位置。若尚无依据，标明待确认。
3. 对照来源检查主体、范围、单位、否定和时间。不要把相关性写成因果。用户只要求版式时，把疑点另列。

## 借鉴作者文风

只用用户指定的文样。观察段落组织、句长变化、称谓、衔接与态度。脚本的句长中位数、人称和问句数仅供观察。模型选取适合这篇文章的表达习惯，保留原有专业术语与语气，不移植文样的经历、立场或事实。

```bash
uv run scripts/review_writing.py revision.md --against original.md --style-sample sample.md --json
```

## 原生修订和批注

```bash
uv run scripts/build_doc.py examples/research.md --format docx --crossrefs --bibliography examples/sample.bib -o out/paper
uv run scripts/revise_docx.py out/paper.docx --author "排版测试" --edits examples/revisions.json -o out/review.docx
uv run scripts/office_check.py out/review.docx --baseline out/paper.docx
```

在 Word 的「审阅」选项卡查看所有标记，可接受或拒绝修订。输出用新文件名，保留原件。使用用户授权的审阅署名，不代签他人姓名。示例见[修改清单](../examples/revisions.json)。

- 清单为数组，按顺序执行。`old` 必须是正文或表格中只出现一次的连续普通文字。仅填写 `comment` 添加批注。`new` 为替换内容，空字符串表示删除。可以在替换后的文字上添加批注。
- 可跨相邻普通文本片段。替换采用首个片段的格式，保留原文各片段的删除记录。跳过不可安全改写的复杂域、书签边界、既有批注范围和非普通文字。遇到不支持的目标会停止，不写出部分成品。
- 已有批注所在段落、跨段落文字、页眉页脚和签名文档不作为自动替换目标。处理含现有修订的文稿时务必在 Word 复核。发布前确认是否应保留批注、署名和被删除的内容。
- 只读检查器 `office_check.py` 检查 Office 包内引用、内容类型、常见 Word 属性顺序和装订线设置。`--baseline` 仅报告比原件多出的问题。仍需查看 Word 的真实分页与外观。
