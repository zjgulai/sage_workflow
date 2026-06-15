---
title: kee-semantic-density-analyzer 成功案例：知识密度热点图
doc_type: other
module: kee-semantic-density-analyzer
topic: success-case-knowledge-density-hotspot-map
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# kee-semantic-density-analyzer 成功案例：知识密度热点图

## Case Context

- Skill Under Test: `kee-semantic-density-analyzer`
- Data Source: Virtual Fixture
- Fixture Version: batch4-20260611
- Case Date: 2026-06-11
- Business Goal: 验证密度分析器能按逻辑、实体、结构信号识别高价值文本区域。

## Input

- 片段 A 是背景叙述，几乎无规则和步骤。
- 片段 B 包含 5 个因果连接词、3 个实体和明确步骤。
- 片段 C 是结论摘要，实体少但有强约束语句。

## Output Summary

- B 被标记为高密度，优先进入 SKU 提取。
- C 被标记为中高密度，需要保留约束语句。
- A 被标记为低密度，只保留摘要或上下文。

## Why This Passed

- 案例覆盖逻辑密度、实体密度和结构密度三个因子。
- 没有执行 LLM 校准，因此证据限定为 dry-run 评分样例。

## Optimization Applied

不改密度公式；补充可解释评分案例，便于后续自动测试数值区间。

## Residual Risk

未连接真实 NLP/LLM 工具，不能证明评分在真实语料上稳定。

## Reuse Guidance

复用本案例时，将输入替换为同类脱敏材料，并保持证据等级为 `L2-fixture-or-dry-run`，除非补充真实读证据或授权执行日志。
