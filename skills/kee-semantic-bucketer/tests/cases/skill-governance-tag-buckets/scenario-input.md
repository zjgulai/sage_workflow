---
title: kee-semantic-bucketer 测试输入：Skill 治理标签分桶
doc_type: other
module: kee-semantic-bucketer
topic: test-input-skill-governance-tag-buckets
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# kee-semantic-bucketer 测试输入：Skill 治理标签分桶

## Case Metadata

- Skill Under Test: `kee-semantic-bucketer`
- Case Slug: `skill-governance-tag-buckets`
- Data Source: Virtual Fixture
- Fixture Version: batch4-20260611
- Business Goal: 验证分桶器能按标签重叠把知识工程 Skill 分为可处理批次。
- Expected Output: 输出桶、成员、重叠依据和需要递归细分的大桶。

## Input Payload

- 8 个 SKU 分别带有 `knowledge-extraction`、`chunking`、`taxonomy`、`skill-governance` 等标签。
- 其中 5 个都含 `knowledge`，但只有 2 个同时含 `taxonomy`。
- 用户要求形成后续批处理队列。

## Constraints

- 不写入真实客户、账号、密钥、订单或外部系统数据。
- 不执行真实外部副作用。
- 结论必须回到输入证据或明确标注为假设。

## Success Criteria

- 触发条件与 Skill 职责一致。
- 输出边界清楚，不越权处理其他 Skill 的任务。
- 关键判断有证据链。
- 缺失输入和残余风险被明确列出。
