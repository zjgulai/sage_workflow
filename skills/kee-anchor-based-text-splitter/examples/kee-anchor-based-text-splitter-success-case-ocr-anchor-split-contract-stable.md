---
title: kee-anchor-based-text-splitter 成功案例：OCR 锚点容错切分合约
doc_type: other
module: kee-anchor-based-text-splitter
topic: success-case-ocr-anchor-split-contract
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# kee-anchor-based-text-splitter 成功案例：OCR 锚点容错切分合约

## Case Context

- Skill Under Test: `kee-anchor-based-text-splitter`
- Data Source: Virtual Fixture
- Fixture Version: batch4-20260611
- Case Date: 2026-06-11
- Business Goal: 验证锚点分割器能处理 OCR 错字，并在锚点重复或过短时拒绝低置信切分。

## Input

- 长文档包含三段：背景、流程、风险。
- 用户给出锚点 `第二部分：执行流程`，OCR 文本中实际为 `第二部份: 执行流程`。
- 另一个锚点 `风险` 在文档中出现 4 次，需要判定为歧义。

## Output Summary

- 接受第一个锚点，标注 fuzzy match 与编辑距离。
- 拒绝第二个锚点作为唯一切分点，因为重复出现造成边界歧义。
- 建议用户提供更长上下文锚点。

## Why This Passed

- 输入中包含 OCR 变体和重复锚点两个边界条件。
- 输出没有重写原文，也没有把歧义锚点强行切分。

## Optimization Applied

不改算法说明；补充可复核的 OCR 容错案例，作为后续脚本化 Levenshtein 测试的基线。

## Residual Risk

当前案例仍为文档夹具，没有运行独立切分脚本。

## Reuse Guidance

复用本案例时，将输入替换为同类脱敏材料，并保持证据等级为 `L2-fixture-or-dry-run`，除非补充真实读证据或授权执行日志。
