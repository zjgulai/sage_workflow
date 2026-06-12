---
title: mkt-main-hub 审批门禁：Momcozy 多渠道营销路由
doc_type: analysis
module: mkt-main-hub
topic: approval-gate-momcozy-multi-channel-marketing-routing
status: stable
created: 2026-06-12
updated: 2026-06-12
owner: self
source: human+ai
---

# mkt-main-hub 审批门禁：Momcozy 多渠道营销路由

## Required Approval Evidence

- 每个被路由子 Skill 的 owner、输入边界和预期 deliverable。
- 发送、投放、发布、CMS、CRM、广告平台和实验平台的审批记录。
- 品牌、claim、合规和增长评审责任人。
- 路由结果进入执行前的人工确认记录。

## Blocked Live Actions

- Hub 只能路由和排序任务，不能直接执行投放、发布、邮件发送或页面修改。
- 缺少子 Skill 审批时，输出必须保持 review queue。
- 不允许声明已经完成真实投放、发布、邮件发送、实验配置或转化提升。
- 任何 live action 必须由对应执行系统和 owner 单独授权。

## Evidence Boundary

证据等级保持 `L2-fixture-or-dry-run`。本案例只证明营销分诊和路由结构可复核，不证明真实执行、真实平台写入或真实业务结果。
