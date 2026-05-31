# Scenario Output

Fixture Version: 2026-04-10-v1
Data Source: Virtual Fixture
Skill Under Test: chunker -> density -> extractor -> normalizer -> bucketer -> similarity

## Execution Result
- Status: PASS
- Rationale: 字段契约完整，节点衔接无断裂，终点产出满足可执行标准。

## Transfer Assets
- Upstream Asset: 市场与品类信号（market/category/price/rating/ACoS）
- Midstream Asset: 决策矩阵（priority/risk/owner）
- Downstream Asset: 行动计划（task/deadline/KPI）

## Decision Output
- Expected Outcome: 输出结构化知识包与去重建议
- 7-day Actions:
  1) 锁定 US 可穿戴吸奶器预算重分配（目标 ACoS -8%）。
  2) DE/FR 市场同步修正文案与关键词，降低低质流量。
  3) 对 `battery duration` 与 `cleaning complexity` 负面主题启动产品与内容双修复。

## Recovery Probe
- Missing field simulation: `market` 缺失时由上游回填默认市场并打标。
- Conflict simulation: `price` 与 `positioning` 冲突时优先保留定位并创建待裁决任务。

## Compliance
- Date: 2026-04-10
- Notes: All evidence derived from virtual fixtures only.
