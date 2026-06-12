---
title: so-amazon-ppc-analyzer 审批门禁：Momcozy PPC 浪费与扩量审计
doc_type: analysis
module: so-amazon-ppc-analyzer
topic: approval-gate-momcozy-ppc-waste-and-scale-audit
status: stable
created: 2026-06-12
updated: 2026-06-12
owner: self
source: human+ai
---

# so-amazon-ppc-analyzer 审批门禁：Momcozy PPC 浪费与扩量审计

## Required Approval Evidence

- Amazon Ads 授权导出、Search Term 数据、ACoS、预算和 campaign id。
- 否定词、预算转移、出价、campaign 创建或手动 campaign 的审批记录。
- Growth owner、广告账户 owner 和 product-claim reviewer。
- 账户变更前的 dry-run diff 或 queue review。

## Blocked Live Actions

- 缺少广告账户授权时，不允许执行 negative keyword、budget、bid 或 campaign mutation。
- 缺少 Growth owner approval 时，只能输出审核建议。
- 没有广告平台日志时，不能声明真实账户变更或投放表现改善。
- 本案例只能输出 waste audit、scale queue 和人工复核建议。

## Evidence Boundary

证据等级保持 `L2-fixture-or-dry-run`。本案例只证明 PPC 审计建议结构可复核，不证明真实广告账户读取、真实账户变更、真实投放表现或真实经营收益。
