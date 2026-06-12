---
title: scm-logistics-optimizer 审批门禁：Momcozy 跨境运输路线规划
doc_type: analysis
module: scm-logistics-optimizer
topic: approval-gate-momcozy-cross-border-routing-plan
status: stable
created: 2026-06-12
updated: 2026-06-12
owner: self
source: human+ai
---

# scm-logistics-optimizer 审批门禁：Momcozy 跨境运输路线规划

## Required Approval Evidence

- HS code、材质声明、FBA carton label、进口商信息和目的仓信息复核记录。
- 空运、LCL、拆分发货或延迟等待方案的成本、时效和库存风险审批。
- 货代、承运商、仓库或 ERP/TMS 写入权限审批。
- 执行前的订舱 owner 和确认时间。

## Blocked Live Actions

- 缺少单证门禁时，不允许 booking、split shipment、expedite 或 carrier update。
- 不允许向货代、承运商、仓库、ERP、TMS 或外部系统写入。
- 不允许声明订舱已完成、路线已变更或运输时效已确认。
- 本案例只能输出路线选项和审批待办。

## Evidence Boundary

证据等级保持 `L2-fixture-or-dry-run`。本案例只证明运输路线方案和门禁结构可复核，不证明真实订舱、真实承运商确认或真实物流执行。
