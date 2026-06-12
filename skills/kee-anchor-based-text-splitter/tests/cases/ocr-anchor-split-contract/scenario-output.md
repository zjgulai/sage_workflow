---
title: kee-anchor-based-text-splitter 测试输出：OCR 锚点容错切分合约
doc_type: other
module: kee-anchor-based-text-splitter
topic: test-output-ocr-anchor-split-contract
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# kee-anchor-based-text-splitter 测试输出：OCR 锚点容错切分合约

## Verdict

- Result: pass
- Confidence: medium
- Rationale: 输出覆盖 `kee-anchor-based-text-splitter` 的核心职责，并明确保留证据等级边界。

## Output

- 接受第一个锚点，标注 fuzzy match 与编辑距离。
- 拒绝第二个锚点作为唯一切分点，因为重复出现造成边界歧义。
- 建议用户提供更长上下文锚点。

## Evidence Trace

- 输入中包含 OCR 变体和重复锚点两个边界条件。
- 输出没有重写原文，也没有把歧义锚点强行切分。

## Assumptions

- `Virtual Fixture` 可用于 L2 fixture/dry-run 证据，不可升级为真实生产证明。
- 用户会在真实执行前补齐缺失文件、时间戳、原始链接或审批记录。

## Missing Inputs

- 没有真实外部系统执行日志。
- 没有客户授权或生产侧副作用记录。

## Follow-up Actions

- 若该 Skill 有脚本入口，将本案例拆成 Python 回归测试。
- 若需要真实案例，补充脱敏真实输入和可公开引用来源。
