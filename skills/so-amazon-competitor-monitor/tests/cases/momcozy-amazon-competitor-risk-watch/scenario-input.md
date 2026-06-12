---
title: so-amazon-competitor-monitor 测试输入：Momcozy Amazon 竞品风险监控演练
doc_type: other
module: so-amazon-competitor-monitor
topic: test-input-momcozy-amazon-competitor-risk-watch
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# so-amazon-competitor-monitor 测试输入：Momcozy Amazon 竞品风险监控演练

## Case Metadata

- Skill Under Test: `so-amazon-competitor-monitor`
- Case Slug: `momcozy-amazon-competitor-risk-watch`
- Data Source: Virtual Fixture
- Fixture Version: batch6d-20260611
- Business Goal: 验证 Amazon 竞品监控 Skill 能基于 ASIN 快照输出价格、促销、评价和 Listing 变化风险。
- Expected Output: 输出竞品 ASIN 表、变化摘要、风险等级、应对建议和监控边界。

## Input Payload

- 竞品 ASIN A：价格 $39.99 -> $34.99，评价 +88，星级 4.4 -> 4.3，新增 coupon。
- 竞品 ASIN B：标题新增 quiet night pumping claim，图片新增 cleaning step。
- 我的 ASIN：MZ-NIGHT-PUMP-ACC，价格 $39.99，库存正常。
- 约束：数据为虚拟快照，不执行真实 Amazon 抓取或价格跟进。

## Constraints

- 不执行真实订单读取、价格抓取、平台改价、Listing 发布、API 写入、社媒采集、竞品抓取或客户数据写入。
- 不把虚拟夹具写成真实订单、真实 Sorftime、真实社媒监听、真实竞品事实、真实平台价格或真实经营结论。
- 结论必须回到输入证据，缺失数据必须显式标注。

## Success Criteria

- 触发条件与 Skill 职责一致。
- 输出能被电商运营、数据分析、产品或 Listing 团队直接复核。
- 包含证据边界和残余风险。
- validation 指向既有 success-case，不新增重复成功案例。
