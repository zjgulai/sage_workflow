---
title: ecom-quarterly-strategy 测试输入：Momcozy 季度增长计划演练
doc_type: other
module: ecom-quarterly-strategy
topic: test-input-momcozy-quarterly-growth-plan-drill
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# ecom-quarterly-strategy 测试输入：Momcozy 季度增长计划演练

## Case Metadata

- Skill Under Test: `ecom-quarterly-strategy`
- Case Slug: `momcozy-quarterly-growth-plan-drill`
- Data Source: Virtual Fixture
- Fixture Version: batch6d-20260611
- Business Goal: 验证季度战略 Skill 能基于 90 天经营摘要输出趋势、年度进度、风险和下季度策略。
- Expected Output: 输出季度 KPI、月度趋势、年度目标预测、战略洞察、风险和行动计划。

## Input Payload

- 季度：2026 Q2，虚拟聚合数据。
- 4 月收入 $452,000，5 月 $486,000，6 月预估 $510,000；Q2 目标 $1,500,000。
- 年度目标 $6,200,000，Q1 实际 $1,320,000，Q2 预估 $1,448,000。
- 主要问题：退款率上升、库存可售天数下降、TikTok Shop 增长快但不稳定。

## Constraints

- 不执行真实订单读取、价格抓取、平台改价、Listing 发布、API 写入、社媒采集、竞品抓取或客户数据写入。
- 不把虚拟夹具写成真实订单、真实 Sorftime、真实社媒监听、真实竞品事实、真实平台价格或真实经营结论。
- 结论必须回到输入证据，缺失数据必须显式标注。

## Success Criteria

- 触发条件与 Skill 职责一致。
- 输出能被电商运营、数据分析、产品或 Listing 团队直接复核。
- 包含证据边界和残余风险。
- validation 指向既有 success-case，不新增重复成功案例。
