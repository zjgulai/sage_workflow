---
title: kee-knowledge-similarity-analyzer 成功案例：重复与冲突 SKU 关系图
doc_type: other
module: kee-knowledge-similarity-analyzer
topic: success-case-duplicate-conflict-sku-map
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# kee-knowledge-similarity-analyzer 成功案例：重复与冲突 SKU 关系图

## Case Context

- Skill Under Test: `kee-knowledge-similarity-analyzer`
- Data Source: Virtual Fixture
- Fixture Version: batch4-20260611
- Case Date: 2026-06-11
- Business Goal: 验证相似度分析器能区分重复、冲突和独立知识关系。

## Input

- SKU-A：适用于亚马逊 Listing 标题优化，输出标题重写规则。
- SKU-B：同样适用于亚马逊 Listing 标题优化，但要求禁止加入品牌词。
- SKU-C：适用于库存补货阈值计算，输出 reorder band。

## Output Summary

- A/B 被标记为 Anchor 高相似、Logic 中相似、Outcome 冲突。
- A/C 与 B/C 被标记为独立关系。
- 建议先人工解决 A/B 的品牌词策略冲突，再合并。

## Why This Passed

- 案例覆盖同场景不同输出的冲突识别。
- 没有声称调用真实 embedding API，只记录结构化判断结果。

## Optimization Applied

不修改模型依赖说明；补齐无 API 情况下的 dry-run 关系分类案例。

## Residual Risk

没有真实向量相似度分数，不能声明 embedding 性能达标。

## Reuse Guidance

复用本案例时，将输入替换为同类脱敏材料，并保持证据等级为 `L2-fixture-or-dry-run`，除非补充真实读证据或授权执行日志。
