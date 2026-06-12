---
title: ecom-promo-analysis 测试输入：Momcozy 促销 ROI 复盘演练
doc_type: other
module: ecom-promo-analysis
topic: test-input-momcozy-promo-roi-retrospective
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# ecom-promo-analysis 测试输入：Momcozy 促销 ROI 复盘演练

## Case Metadata

- Skill Under Test: `ecom-promo-analysis`
- Case Slug: `momcozy-promo-roi-retrospective`
- Data Source: Virtual Fixture
- Fixture Version: batch6d-20260611
- Business Goal: 验证大促分析 Skill 能把活动期订单、成本和基准期数据转成 ROI、增量收入和优化建议。
- Expected Output: 输出活动概览、基准对比、成本拆分、ROI、阶段表现、异常和下一次活动建议。

## Input Payload

- 活动：2026 Mother's Day night routine bundle，周期 7 天。
- 活动期收入 $128,000，基准期收入 $82,000，广告花费 $18,000，折扣成本 $9,600，物流补贴 $3,200。
- 订单 2,980，新客 1,120，退款额 $4,900，库存末值 180 件。
- 约束：缺少真实毛利和归因日志，ROI 只能按夹具估算。

## Constraints

- 不执行真实订单读取、价格抓取、平台改价、Listing 发布、API 写入、社媒采集、竞品抓取或客户数据写入。
- 不把虚拟夹具写成真实订单、真实 Sorftime、真实社媒监听、真实竞品事实、真实平台价格或真实经营结论。
- 结论必须回到输入证据，缺失数据必须显式标注。

## Success Criteria

- 触发条件与 Skill 职责一致。
- 输出能被电商运营、数据分析、产品或 Listing 团队直接复核。
- 包含证据边界和残余风险。
- validation 指向既有 success-case，不新增重复成功案例。
