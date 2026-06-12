---
title: mkt-paid-ads 评审量表：Momcozy PPC 预算重分配
doc_type: analysis
module: mkt-paid-ads
topic: review-rubric-momcozy-ppc-budget-reallocation
status: stable
created: 2026-06-12
updated: 2026-06-12
owner: self
source: human+ai
---

# mkt-paid-ads 评审量表：Momcozy PPC 预算重分配

## Review Dimensions

- Metric correctness：必须复核 spend、sales、orders、ACOS 和 CPA 计算。
- Decision clarity：scale、reduce、localize 和 hold 决策必须基于 fixture 指标。
- Approval boundary：预算、出价和产品 claim 变更必须标注负责人审批。
- Mutation safety：输出不能自动改 bid、budget、campaign 或 ad copy。
- Evidence humility：fixture 结果不得写成真实广告后台表现。

## Fail-Closed Gates

- 没有广告账户授权时，不能执行 bid、budget 或 campaign mutation。
- 缺少 Growth owner approval 时，不能扩量或调整预算。
- 没有真实广告平台日志时，不能声明变更已经生效。

## Evidence Boundary

证据等级保持 `L2-fixture-or-dry-run`。本案例只证明 PPC 预算建议结构和计算可复核，不证明真实广告账户读取、真实预算变更、真实投放表现或真实经营收益。
