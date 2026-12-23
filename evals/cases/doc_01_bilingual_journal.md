---
title: 稀薄大气旋翼验证与分布式推理评测的双语样稿
subtitle: Bilingual Stress Test for Bounded Template Pagination and Micro-Typography
author: 评测样例组
date: 2026-12-23
preset: academic
---

**摘要**：本文构建一份脱敏的中英双语学术短文评测样稿，重点检验模板约束下的有界分页收敛、长标识符宽表折行、显示公式排版、数字与单位防跨行（如 10 m、21.8 s、846 MB 与 2026 年 3 月 12 日）以及含长链接参考文献的稳定性。

**关键词**：双语排版；有界分页；断行保护；三线表

# 1 理论模型与延迟上界

设系统端到端延迟由计算时间 $T_{\text{comp}}$ 与通信时间 $T_{\text{comm}}$ 组成，其聚合上界表示为：

$$T_{\text{total}} = \sum_{i=1}^{k} \left( \frac{N_i \cdot C_i}{R_{\text{peak}} \cdot \eta_i} + \frac{B_i}{W_{\text{RDMA}}} \right) + \Delta_{\text{sync}}$$

在模拟基准测试中，基础位移为 10 m，峰值航程达到 266 m，耗时 21.8 s，单份证明体积为 846 MB，观测截止于 2026 年 3 月 12 日。

# 2 跨平台宽表与指标对照

表 1 汇总了三类典型工作负载在不同精度与硬件约束下的关键指标。

| 工作负载标识 | 权重与缓存格式 | 实测吞吐 | P99 延迟 | 峰值显存 | 误差上界 |
|---|---|---:|---:|---:|---:|
| FlashAttention-3-Prefill | FP8-E4M3-TensorCore | 3,960 tok/s | 145 ms | 62.4 GB | 0.12% |
| Ingenuity-Autonomy-Loop | INT16-FixedPoint-IMU | 500 Hz | 2.0 ms | 18.5 MB | 0.04 m |
| ZivSumcheck-GPT2-Small | BF16-QuadraticExt | 0.014 tok/s | 21.8 s | 846 MB | $2^{-85}$ |

# 3 讨论与局限

本样稿用于评测自动化排版引擎在模板参数约束下的分页收敛能力与微排版细节。有界分页优化仅微调段距与表边距，严格锁定模板原字号与页边距 [1, 2]。

# 参考文献

[1] NASA Jet Propulsion Laboratory. Mars Helicopter Ingenuity Flight Log and Aerodynamic Telemetry Archive (2021). Available: https://mars.nasa.gov/technology/helicopter/status/ingenuity-flight-log-archive-2021-telemetry-summary.
[2] Dao, T., Shah, J., Bikshandi, G., et al. FlashAttention-3: Fast and Accurate Attention with Asynchrony and Low-precision. Advances in Neural Information Processing Systems (NeurIPS 2024).
