---
title: kee-semantic-density-analyzer 测试输出：知识密度热点图
doc_type: other
module: kee-semantic-density-analyzer
topic: test-output-knowledge-density-hotspot-map
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# kee-semantic-density-analyzer 测试输出：知识密度热点图

## Verdict

- Result: pass
- Confidence: medium
- Rationale: 输出覆盖 `kee-semantic-density-analyzer` 的核心职责，并明确保留证据等级边界。

## Output

- B 被标记为高密度，优先进入 SKU 提取。
- C 被标记为中高密度，需要保留约束语句。
- A 被标记为低密度，只保留摘要或上下文。

## Evidence Trace

- 案例覆盖逻辑密度、实体密度和结构密度三个因子。
- 没有执行 LLM 校准，因此证据限定为 dry-run 评分样例。

## Assumptions

- `Virtual Fixture` 可用于 L2 fixture/dry-run 证据，不可升级为真实生产证明。
- 用户会在真实执行前补齐缺失文件、时间戳、原始链接或审批记录。

## Missing Inputs

- 没有真实外部系统执行日志。
- 没有客户授权或生产侧副作用记录。

## Follow-up Actions

- 若该 Skill 有脚本入口，将本案例拆成 Python 回归测试。
- 若需要真实案例，补充脱敏真实输入和可公开引用来源。
