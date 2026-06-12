---
title: kee-knowledge-similarity-analyzer 测试输出：重复与冲突 SKU 关系图
doc_type: other
module: kee-knowledge-similarity-analyzer
topic: test-output-duplicate-conflict-sku-map
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# kee-knowledge-similarity-analyzer 测试输出：重复与冲突 SKU 关系图

## Verdict

- Result: pass
- Confidence: medium
- Rationale: 输出覆盖 `kee-knowledge-similarity-analyzer` 的核心职责，并明确保留证据等级边界。

## Output

- A/B 被标记为 Anchor 高相似、Logic 中相似、Outcome 冲突。
- A/C 与 B/C 被标记为独立关系。
- 建议先人工解决 A/B 的品牌词策略冲突，再合并。

## Evidence Trace

- 案例覆盖同场景不同输出的冲突识别。
- 没有声称调用真实 embedding API，只记录结构化判断结果。

## Assumptions

- `Virtual Fixture` 可用于 L2 fixture/dry-run 证据，不可升级为真实生产证明。
- 用户会在真实执行前补齐缺失文件、时间戳、原始链接或审批记录。

## Missing Inputs

- 没有真实外部系统执行日志。
- 没有客户授权或生产侧副作用记录。

## Follow-up Actions

- 若该 Skill 有脚本入口，将本案例拆成 Python 回归测试。
- 若需要真实案例，补充脱敏真实输入和可公开引用来源。
