---
preset: resume
resume_style: modern
name: 林知行
role: AI 应用开发实习生
phone: 138-0000-2026
email: zhixing.lin@example.edu.cn
github: github.com/zhixing-lin
website: zhixing.dev
location: 北京 / 上海
availability: 可实习 4–6 个月 · 每周到岗 5 天
---

# 教育背景

## 某双一流大学 · 计算机科学与技术（本科） | GPA 3.78/4.0（前 15%） | 2023.09 – 2027.06

*主修课程：数据结构与算法、操作系统、计算机网络、数据库系统、自然语言处理、机器学习*

- 校级优秀学生奖学金（2024、2025）；ICPC 区域赛铜奖，独立维护开源 LLM 评测工具（180+ Stars）。

# 核心项目

## 面向复杂任务的多工具协同 Agent 系统 | 独立开发 · [GitHub](https://github.com/zhixing-lin/mcp-workflow-agent) | 2026.07 – 至今

*技术栈：Python, LangGraph, MCP, FastAPI, Pydantic, Redis, Langfuse, Docker*

- **工作流编排**：针对单次 LLM 调用难以处理多步规划与外部工具交互的痛点，基于 `LangGraph` 设计带状态回溯与条件路由的 ReAct 状态图，通过 `MCP` 接入文档检索、代码沙箱与 SQL 查询工具。
- **稳定性与上下文压缩**：面向长链路调用易出现的参数幻觉、死循环与 Context 膨胀问题，引入 `Pydantic` 强类型 Schema 校验、步数熔断与指数退避重试，并设计历史工具结果摘要策略，单次复杂任务 Token 消耗降低 **32%**。
- **工程落地与评测闭环**：使用 `FastAPI` + SSE 实现流式推理与 `Redis` 会话持久化，接入 `Langfuse` 追踪各节点耗时；自建 **80 条** 真实场景测试集并结合 LLM-as-a-Judge 迭代优化，端到端任务成功率从 **64%** 提升至 **87%**。

## 基于混合检索与重排的技术文档问答系统（RAG） | 核心开发者 · [Demo](https://zhixing.dev/rag-demo) | 2026.03 – 2026.07

*技术栈：Python, LlamaIndex, Milvus, BGE-Reranker, BM25, FastAPI, RAGAS*

- **版面感知分块**：针对多栏 PDF、表格与跨页段落切分导致的上下文割裂，结合标题层级与父子文档（Parent-Child）策略实现动态分块，完整保留页码与章节元数据以支持答案精确溯源。
- **多路召回与精排**：构建 `BM25` 关键词与稠密向量混合检索管线，叠加 Query 改写与 `BGE-Reranker` 二次重排，有效解决专业术语与缩写漏召回问题。
- **量化评测与延迟优化**：基于 `RAGAS` 在 **100 条** 黄金问答集上做消融对比，Recall@5 从 **62%** 提升至 **84%**，忠实度提升 **19%**；通过异步并发与热点问题 `Redis` 缓存，将 P95 延迟压至 **1.2 s** 内。

## 轻量化 Prompt 评测与回归 CLI 工具 | 个人开源 · [GitHub](https://github.com/zhixing-lin/evalkit) | 2025.11 – 2026.02

*技术栈：Python, asyncio, SQLite, Pytest, GitHub Actions*

- 设计 YAML 驱动的批量评测流水线，支持多模型并行请求、结构化断言与基线差异报告导出，将团队每次 Prompt 迭代的回归验证耗时从约 **25 min** 缩短至 **2 min** 以内。

# 科研与工程经历

## 校内智能软件工程实验室 | 本科生助研 | 2025.09 – 至今

- 参与代码库问答与缺陷定位 Benchmark 构建，清洗并标注 **1200+** 条真实 Pull Request 样本；协助搭建 Docker 隔离评测环境与自动化 CI 检查，支撑组内 **2 篇** 在投论文实验。

# 专业技能

- **AI 与 Agent 工程**：熟练使用 Python、`LangGraph` / `LangChain` 构建多步骤 Agent 工作流；熟悉 Function Calling、`MCP` 协议、Prompt 结构化输出与上下文工程（Context Engineering）。
- **RAG 与检索评测**：掌握混合检索（`BM25` + 向量）、父子文档分块与 Rerank 精排；熟悉 `Milvus` / `Qdrant` / `pgvector` 及 `RAGAS`、`Langfuse` 评测与可观测链路。
- **后端与工程基础**：熟悉 `FastAPI`、`asyncio` 异步并发、SSE 流式接口、`Redis` 缓存、`PostgreSQL` 与 `Docker` 容器化部署；具备良好的 Git 协作、Linux 排障与单元测试习惯。
- **语言与其它**：CET-6（592），可流畅阅读英文技术文档与前沿论文；熟悉 TypeScript / Go 基础语法。
