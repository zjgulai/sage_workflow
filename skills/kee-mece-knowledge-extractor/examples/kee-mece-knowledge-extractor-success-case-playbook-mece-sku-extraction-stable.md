---
title: kee-mece-knowledge-extractor 成功案例：流程文档 MECE SKU 提取
doc_type: other
module: kee-mece-knowledge-extractor
topic: success-case-playbook-mece-sku-extraction
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# kee-mece-knowledge-extractor 成功案例：流程文档 MECE SKU 提取

## Case Context

- Skill Under Test: `kee-mece-knowledge-extractor`
- Data Source: Virtual Fixture
- Fixture Version: batch4-20260611
- Case Date: 2026-06-11
- Business Goal: 验证提取器能从短流程文档中拆出互斥且完备的知识单元。

## Input

- 文档片段描述：先判断需求密度，再按章节分块，然后对高密度块提取 SKU，最后做术语归一化。
- 用户要求生成可进入知识库的 Core + Flex Schema 草案。
- 禁止把同一动作拆成重复 SKU。

## Output Summary

- 提取 4 个 SKU：密度判断、章节分块、高密度提取、术语归一化。
- 每个 SKU 保留 source span 和适用条件。
- 标注原文缺少失败处理策略，不能补写为事实。

## Why This Passed

- 案例检查 MECE 的互斥、完备和来源追溯。
- 输出限制在输入给出的流程，不扩写不存在的执行细节。

## Optimization Applied

不改 `SKILL.md`；本轮补齐流程文档提取的成功案例。

## Residual Risk

没有使用真实长文档，不能证明大规模提取稳定性。

## Reuse Guidance

复用本案例时，将输入替换为同类脱敏材料，并保持证据等级为 `L2-fixture-or-dry-run`，除非补充真实读证据或授权执行日志。
