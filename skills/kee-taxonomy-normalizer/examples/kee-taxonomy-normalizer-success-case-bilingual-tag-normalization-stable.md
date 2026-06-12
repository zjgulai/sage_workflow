---
title: kee-taxonomy-normalizer 成功案例：中英标签归一化
doc_type: other
module: kee-taxonomy-normalizer
topic: success-case-bilingual-tag-normalization
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# kee-taxonomy-normalizer 成功案例：中英标签归一化

## Case Context

- Skill Under Test: `kee-taxonomy-normalizer`
- Data Source: Virtual Fixture
- Fixture Version: batch4-20260611
- Case Date: 2026-06-11
- Business Goal: 验证术语标准化器能区分严格字段和灵活字段的合并边界。

## Input

- `domain_tags` 中出现 `财务分析`、`Financial Analysis`、`financial-analysis`。
- `applicable_objects` 中出现 `Amazon Seller` 和 `Amazon Vendor`。
- 用户要求提高检索召回，但不能误合并不同对象。

## Output Summary

- `domain_tags` 灵活合并为 `financial-analysis`。
- `Amazon Seller` 与 `Amazon Vendor` 在严格模式下不合并。
- 输出术语表、别名表和需要人工确认的边界项。

## Why This Passed

- 案例覆盖严格模式与灵活模式的不同合并策略。
- 没有把所有语言相近词都合并，保留误合并风险。

## Optimization Applied

不改策略表；补齐多语言 taxonomy 成功案例。

## Residual Risk

真实领域词表仍需领域专家复核。

## Reuse Guidance

复用本案例时，将输入替换为同类脱敏材料，并保持证据等级为 `L2-fixture-or-dry-run`，除非补充真实读证据或授权执行日志。
