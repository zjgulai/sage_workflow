---
title: kee-semantic-density-analyzer 测试输入：知识密度热点图
doc_type: other
module: kee-semantic-density-analyzer
topic: test-input-knowledge-density-hotspot-map
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# kee-semantic-density-analyzer 测试输入：知识密度热点图

## Case Metadata

- Skill Under Test: `kee-semantic-density-analyzer`
- Case Slug: `knowledge-density-hotspot-map`
- Data Source: Virtual Fixture
- Fixture Version: batch4-20260611
- Business Goal: 验证密度分析器能按逻辑、实体、结构信号识别高价值文本区域。
- Expected Output: 输出分段评分、证据因子和提取优先级。

## Input Payload

- 片段 A 是背景叙述，几乎无规则和步骤。
- 片段 B 包含 5 个因果连接词、3 个实体和明确步骤。
- 片段 C 是结论摘要，实体少但有强约束语句。

## Constraints

- 不写入真实客户、账号、密钥、订单或外部系统数据。
- 不执行真实外部副作用。
- 结论必须回到输入证据或明确标注为假设。

## Success Criteria

- 触发条件与 Skill 职责一致。
- 输出边界清楚，不越权处理其他 Skill 的任务。
- 关键判断有证据链。
- 缺失输入和残余风险被明确列出。
