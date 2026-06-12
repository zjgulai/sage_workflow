---
title: so-ecommerce-price-monitor 审批门禁：Momcozy 跨平台价格监控
doc_type: analysis
module: so-ecommerce-price-monitor
topic: approval-gate-momcozy-cross-platform-price-watch
status: stable
created: 2026-06-12
updated: 2026-06-12
owner: self
source: human+ai
---

# so-ecommerce-price-monitor 审批门禁：Momcozy 跨平台价格监控

## Required Approval Evidence

- Amazon、Shopify、eBay、Walmart 等平台的授权价格来源和采集时间。
- seller authorization、MAP floor、竞品均价和渠道经理复核记录。
- 截屏取证、价格 API 日志、促销日历和渠道动作审批。
- 任何改价、投诉、渠道通知或商品状态变更前的人工确认。

## Blocked Live Actions

- 缺少授权时，不允许抓取、改价、投诉、通知渠道或更新商品配置。
- 不允许声明真实平台价格已经抓取或变更。
- 没有审批记录时，price watch 只能进入 manual review queue。
- 本案例只能输出价格指数、风险标签和复核待办。

## Evidence Boundary

证据等级保持 `L2-fixture-or-dry-run`。本案例只证明跨平台价格监控结构可复核，不证明真实平台价格抓取、真实渠道动作或真实价格变更。
