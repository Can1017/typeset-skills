---
title: 《算法设计与分析》二分查找与循环不变式讲义
author: 课程教学评测样例
date: 2026-12-23
preset: notes
font_pack: editorial
callout_style: surface
toc: true
---

# 1 问题定义与边界不变式

给定长度为 $n$ 的单调非降数组 $A[0 \dots n-1]$ 与目标值 $x$，求满足 $A[i] \ge x$ 的最小下标 $i$（若不存在则返回 $n$）。采用**左闭右开区间** $[l, r)$ 可将所有边界情形统一为单一循环不变式：

$$A[0 \dots l-1] < x \quad \land \quad A[r \dots n-1] \ge x$$

> [!IMPORTANT]
> 每次迭代必须保证区间长度 $r - l$ 严格递减。当 $l < r$ 时，中点 $m = l + \lfloor (r - l)/2 \rfloor$ 满足 $l \le m < r$，因此无论更新 $l \leftarrow m + 1$ 还是 $r \leftarrow m$，循环必然在 $\lceil \log_2(n+1) \rceil$ 步内终止。

# 2 参考实现与复杂度分析

```python
def lower_bound(arr: list[int], target: int) -> int:
    left, right = 0, len(arr)
    while left < right:
        mid = left + (right - left) // 2
        if arr[mid] < target:
            left = mid + 1
        else:
            right = mid
    return left
```

| 边界情形 | 输入数组 | 目标值 $x$ | 返回值 | 触发分支 |
|---|---|---:|---:|---|
| 空数组 | `[]` | 5 | 0 | 不进循环 |
| 小于全部元素 | `[2, 4, 6]` | 1 | 0 | 仅左移 `right` |
| 大于全部元素 | `[2, 4, 6]` | 9 | 3 | 仅右移 `left` |
| 含重复元素 | `[2, 4, 4, 6]` | 4 | 1 | 命中首个 4 |

<!-- pagebreak -->

# 3 随堂练习与参考答案

1. **边界改错**：若将上述代码中 `right = mid` 误写为 `right = mid - 1`，请给出一个反例并说明不变式在哪一步被破坏。
2. **参考答案**：取 `arr = [4, 6]`、`target = 4`。首轮 `mid = 0` 满足 `arr[0] >= 4`，若执行 `right = mid - 1 = -1`，则循环提前终止并返回 `0`（偶发正确）；改取 `arr = [2, 4, 6]`、`target = 4`，首轮 `mid = 1`，执行 `right = 0` 后破坏 $A[r] \ge x$ 不变式，最终误返回 `0`。
