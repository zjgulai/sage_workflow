---
title: ecom-monthly-review 测试输入：Momcozy 月度经营复盘演练
doc_type: other
module: ecom-monthly-review
topic: test-input-momcozy-monthly-business-review-drill
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# ecom-monthly-review 测试输入：Momcozy 月度经营复盘演练

## Case Metadata

- Skill Under Test: `ecom-monthly-review`
- Case Slug: `momcozy-monthly-business-review-drill`
- Data Source: Virtual Fixture
- Fixture Version: batch6d-20260611
- Business Goal: 验证月度复盘 Skill 能基于 30 天经营摘要输出 KPI、趋势、问题诊断和行动队列。
- Expected Output: 输出月度 KPI、环比对比、趋势判断、异常原因、风险清单和下月动作。

## Input Payload

- 周期：2026-05-01 至 2026-05-31，虚拟聚合数据。
- 本月收入 $486,000，订单 12,400，AOV $39.19，退款率 4.1%。
- 上月收入 $452,000，订单 11,900，AOV $37.98，退款率 3.2%。
- 目标：收入 $500,000，退款率低于 3.5%，Amazon 库存可售天数不低于 21 天。

## Constraints

- 不执行真实订单读取、价格抓取、平台改价、Listing 发布、API 写入、社媒采集、竞品抓取或客户数据写入。
- 不把虚拟夹具写成真实订单、真实 Sorftime、真实社媒监听、真实竞品事实、真实平台价格或真实经营结论。
- 结论必须回到输入证据，缺失数据必须显式标注。

## Success Criteria

- 触发条件与 Skill 职责一致。
- 输出能被电商运营、数据分析、产品或 Listing 团队直接复核。
- 包含证据边界和残余风险。
- validation 指向既有 success-case，不新增重复成功案例。
