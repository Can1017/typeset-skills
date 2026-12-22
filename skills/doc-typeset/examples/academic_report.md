---
title: 面向可信云推理的零知识验证框架调研
subtitle: 从算术电路到哈希型简洁论证
author: 研究小组
org: 应用密码学课程报告
date: 2026-12-18
mode: academic
cover: true
toc: true
---

**摘　要**：云端大语言模型推理面临参数保密性与计算可审计性难以兼得的挑战。本文梳理了从早期算术电路到基于 Sumcheck 与哈希承诺的现代简洁论证演进脉络，分析浮点语义与整数模型的权衡，并以核心参数对照表总结典型系统的性能与安全边界。

**关键词**：零知识证明；可验证推理；Sumcheck 协议；哈希承诺

# 1　研究背景

设服务商对模型权重 $\theta$ 发布密码学承诺 $C$，公开输入提示词为 $x$，约定计算规范为 $P$，输出得分为 $y$。理想的可验证计算目标可形式化为：[^fn1]

$$C = \mathrm{Com}(\theta;\, r) \text{，} \qquad y = F_P(\theta,\, x).$$

上述两条等式分别承担模型身份绑定与推理规范一致性两项职责 [1]。

## 1.1　典型系统对照

表 1 汇总了两类代表性可验证推理路线的核心特征。

表 1　代表性可验证推理路线核心参数对比[^fn2]

| 对比维度 | 精确浮点证明路线 | 大规模整数证明路线 |
|---|---|---|
| 算术语义 | 一次正确舍入（BF16） | 精确整数模型 + 接受策略 |
| 证明体积 | 846 MB | 18.78 MB |
| 验证时间（单线程 CPU） | 21.0 s | 21.0 s |

# 参考文献

[1] LUND C, FORTNOW L, KARLOFF H, et al. Algebraic methods for interactive proof systems[J]. Journal of the ACM, 1992, 39(4): 859-868.

[2] THALER J. Time-optimal interactive proofs for circuit evaluation[C]//Annual Cryptology Conference (CRYPTO 2013). Berlin: Springer, 2013: 71-89.

[^fn1]: 理想目标下，客户端需通过可信渠道获知模型承诺 $C$，而非直接信任待检推理服务器下发的承诺值。
[^fn2]: 数据仅作格式与排版范例演示，具体实验条件请参见对应原始文献 [1, 2]。
