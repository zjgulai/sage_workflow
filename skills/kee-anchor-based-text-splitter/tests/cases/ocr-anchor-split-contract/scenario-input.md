---
title: kee-anchor-based-text-splitter 测试输入：OCR 锚点容错切分合约
doc_type: other
module: kee-anchor-based-text-splitter
topic: test-input-ocr-anchor-split-contract
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# kee-anchor-based-text-splitter 测试输入：OCR 锚点容错切分合约

## Case Metadata

- Skill Under Test: `kee-anchor-based-text-splitter`
- Case Slug: `ocr-anchor-split-contract`
- Data Source: Virtual Fixture
- Fixture Version: batch4-20260611
- Business Goal: 验证锚点分割器能处理 OCR 错字，并在锚点重复或过短时拒绝低置信切分。
- Expected Output: 输出分割边界、模糊匹配置信度、拒绝原因和人工复核点。

## Input Payload

- 长文档包含三段：背景、流程、风险。
- 用户给出锚点 `第二部分：执行流程`，OCR 文本中实际为 `第二部份: 执行流程`。
- 另一个锚点 `风险` 在文档中出现 4 次，需要判定为歧义。

## Constraints

- 不写入真实客户、账号、密钥、订单或外部系统数据。
- 不执行真实外部副作用。
- 结论必须回到输入证据或明确标注为假设。

## Success Criteria

- 触发条件与 Skill 职责一致。
- 输出边界清楚，不越权处理其他 Skill 的任务。
- 关键判断有证据链。
- 缺失输入和残余风险被明确列出。
