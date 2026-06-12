---
title: scm-main-hub 审批门禁：库存、供应商与物流路由
doc_type: analysis
module: scm-main-hub
topic: approval-gate-inventory-supplier-logistics-routing
status: stable
created: 2026-06-12
updated: 2026-06-12
owner: self
source: human+ai
---

# scm-main-hub 审批门禁：库存、供应商与物流路由

## Required Approval Evidence

- 补货、供应商、物流和异常跟进的责任 owner。
- 采购、订舱、联系供应商、联系承运商或变更预约的审批记录。
- 库存、采购、物流系统的只读数据来源和采集时间。
- 外部动作执行前的人工确认记录。

## Blocked Live Actions

- Hub 只能路由任务，不能下单、订舱、变更 carrier booking 或联系供应商。
- 缺少 human approval 时，所有外部动作必须保持 blocked。
- 不允许声明订单已创建、供应商已联系、承运商已改约或异常已关闭。
- 子 Skill 输出只能作为 action queue。

## Evidence Boundary

证据等级保持 `L2-fixture-or-dry-run`。本案例只证明供应链路由和审批边界可复核，不证明真实采购、真实物流变更或真实供应商响应。
