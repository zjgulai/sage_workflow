---
title: kee-taxonomy-normalizer 测试输入：中英标签归一化
doc_type: other
module: kee-taxonomy-normalizer
topic: test-input-bilingual-tag-normalization
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# kee-taxonomy-normalizer 测试输入：中英标签归一化

## Case Metadata

- Skill Under Test: `kee-taxonomy-normalizer`
- Case Slug: `bilingual-tag-normalization`
- Data Source: Virtual Fixture
- Fixture Version: batch4-20260611
- Business Goal: 验证术语标准化器能区分严格字段和灵活字段的合并边界。
- Expected Output: 输出 canonical term、alias map、拒绝合并列表和人工复核项。

## Input Payload

- `domain_tags` 中出现 `财务分析`、`Financial Analysis`、`financial-analysis`。
- `applicable_objects` 中出现 `Amazon Seller` 和 `Amazon Vendor`。
- 用户要求提高检索召回，但不能误合并不同对象。

## Constraints

- 不写入真实客户、账号、密钥、订单或外部系统数据。
- 不执行真实外部副作用。
- 结论必须回到输入证据或明确标注为假设。

## Success Criteria

- 触发条件与 Skill 职责一致。
- 输出边界清楚，不越权处理其他 Skill 的任务。
- 关键判断有证据链。
- 缺失输入和残余风险被明确列出。
