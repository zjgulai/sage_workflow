---
title: kee-mece-knowledge-extractor 测试输入：流程文档 MECE SKU 提取
doc_type: other
module: kee-mece-knowledge-extractor
topic: test-input-playbook-mece-sku-extraction
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# kee-mece-knowledge-extractor 测试输入：流程文档 MECE SKU 提取

## Case Metadata

- Skill Under Test: `kee-mece-knowledge-extractor`
- Case Slug: `playbook-mece-sku-extraction`
- Data Source: Virtual Fixture
- Fixture Version: batch4-20260611
- Business Goal: 验证提取器能从短流程文档中拆出互斥且完备的知识单元。
- Expected Output: 输出不重叠 SKU、来源片段、适用对象和遗漏风险。

## Input Payload

- 文档片段描述：先判断需求密度，再按章节分块，然后对高密度块提取 SKU，最后做术语归一化。
- 用户要求生成可进入知识库的 Core + Flex Schema 草案。
- 禁止把同一动作拆成重复 SKU。

## Constraints

- 不写入真实客户、账号、密钥、订单或外部系统数据。
- 不执行真实外部副作用。
- 结论必须回到输入证据或明确标注为假设。

## Success Criteria

- 触发条件与 Skill 职责一致。
- 输出边界清楚，不越权处理其他 Skill 的任务。
- 关键判断有证据链。
- 缺失输入和残余风险被明确列出。
