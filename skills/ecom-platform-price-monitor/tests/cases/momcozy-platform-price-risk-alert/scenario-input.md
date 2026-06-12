---
title: ecom-platform-price-monitor 测试输入：Momcozy 平台价格风险预警演练
doc_type: other
module: ecom-platform-price-monitor
topic: test-input-momcozy-platform-price-risk-alert
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# ecom-platform-price-monitor 测试输入：Momcozy 平台价格风险预警演练

## Case Metadata

- Skill Under Test: `ecom-platform-price-monitor`
- Case Slug: `momcozy-platform-price-risk-alert`
- Data Source: Virtual Fixture
- Fixture Version: batch6d-20260611
- Business Goal: 验证平台价格监控 Skill 能基于多平台价格快照输出阈值预警、数据来源标签和重定价建议。
- Expected Output: 输出价格变动表、阈值触发、mock/API 来源标注、风险等级和重定价复核队列。

## Input Payload

- 监控 SKU：MZ-NIGHT-PUMP-ACC，MAP floor $37.99，价格变动阈值 8%。
- Amazon 当前 $39.99，上周 $42.99；eBay 当前 $35.49，上周 $39.49；AliExpress 当前 $31.99。
- 数据来源为 mock fixture，不含真实 API 凭证、缓存或抓取日志。
- 约束：不自动改价，不触发真实告警，不执行任何平台 API 写入。

## Constraints

- 不执行真实订单读取、价格抓取、平台改价、Listing 发布、API 写入、社媒采集、竞品抓取或客户数据写入。
- 不把虚拟夹具写成真实订单、真实 Sorftime、真实社媒监听、真实竞品事实、真实平台价格或真实经营结论。
- 结论必须回到输入证据，缺失数据必须显式标注。

## Success Criteria

- 触发条件与 Skill 职责一致。
- 输出能被电商运营、数据分析、产品或 Listing 团队直接复核。
- 包含证据边界和残余风险。
- validation 指向既有 success-case，不新增重复成功案例。
