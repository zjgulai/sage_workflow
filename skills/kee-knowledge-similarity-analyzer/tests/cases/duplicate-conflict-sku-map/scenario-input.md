---
title: kee-knowledge-similarity-analyzer 测试输入：重复与冲突 SKU 关系图
doc_type: other
module: kee-knowledge-similarity-analyzer
topic: test-input-duplicate-conflict-sku-map
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# kee-knowledge-similarity-analyzer 测试输入：重复与冲突 SKU 关系图

## Case Metadata

- Skill Under Test: `kee-knowledge-similarity-analyzer`
- Case Slug: `duplicate-conflict-sku-map`
- Data Source: Virtual Fixture
- Fixture Version: batch4-20260611
- Business Goal: 验证相似度分析器能区分重复、冲突和独立知识关系。
- Expected Output: 输出 Anchor、Logic、Outcome 三维评分和关系分类。

## Input Payload

- SKU-A：适用于亚马逊 Listing 标题优化，输出标题重写规则。
- SKU-B：同样适用于亚马逊 Listing 标题优化，但要求禁止加入品牌词。
- SKU-C：适用于库存补货阈值计算，输出 reorder band。

## Constraints

- 不写入真实客户、账号、密钥、订单或外部系统数据。
- 不执行真实外部副作用。
- 结论必须回到输入证据或明确标注为假设。

## Success Criteria

- 触发条件与 Skill 职责一致。
- 输出边界清楚，不越权处理其他 Skill 的任务。
- 关键判断有证据链。
- 缺失输入和残余风险被明确列出。
