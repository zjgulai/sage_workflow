---
title: scm-supplier-evaluator 审批门禁：Momcozy 供应商准入风险门禁
doc_type: analysis
module: scm-supplier-evaluator
topic: approval-gate-momcozy-supplier-risk-admission-gate
status: stable
created: 2026-06-12
updated: 2026-06-12
owner: self
source: human+ai
---

# scm-supplier-evaluator 审批门禁：Momcozy 供应商准入风险门禁

## Required Approval Evidence

- 供应商资质、证书、样品测试、第三方验厂和 AQL 记录。
- 采购、质量、合规和法务负责人对试单或准入结论的审批。
- 价格、交期、投诉和证书来源的采集日期与授权边界。
- 联系供应商、下样品单或创建采购单前的人工确认。

## Blocked Live Actions

- 缺少样品测试、验厂或证书复核时，不能正式 approve supplier。
- 缺少采购审批时，不能下试单、创建 PO 或联系供应商。
- 不允许把模拟资料写成真实供应商事实。
- 本案例只能输出风险评级、准入建议和补证清单。

## Evidence Boundary

证据等级保持 `L2-fixture-or-dry-run`。本案例只证明供应商准入门禁结构可复核，不证明真实供应商资质、真实样品测试、真实采购动作或真实供应商响应。
