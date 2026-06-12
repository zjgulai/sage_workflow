---
title: scm-logistics-optimizer 测试输入：Momcozy 跨境运输路线规划
doc_type: other
module: scm-logistics-optimizer
topic: test-input-momcozy-cross-border-routing-plan
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# scm-logistics-optimizer 测试输入：Momcozy 跨境运输路线规划

## Case Metadata

- Skill Under Test: `scm-logistics-optimizer`
- Case Slug: `momcozy-cross-border-routing-plan`
- Data Source: Virtual Fixture
- Fixture Version: batch6b-20260611
- Business Goal: 验证物流优化器能基于时效、成本、重量体积和合规风险生成运输方案，而不是做 shipment tracking。
- Expected Output: 输出路线选择、成本/时效比较、风险门禁、承运方式和缺失单证清单。

## Input Payload

- 货物：夜间泵奶配件，2 CBM，280 kg，从深圳到 US FBA LAX 仓。
- 目标：25 天内可售；预算倾向控制成本，但首批不能断货。
- 备选：快递 $6.8/kg 约 6 天，空运 $4.2/kg 约 10 天，海运 LCL $380/CBM 加目的港费用约 28-35 天。
- 当前缺口：材质说明和 HS code 复核未完成。

## Constraints

- 不执行真实平台发布、广告修改、外联发送、供应链下单、物流订舱、站点发布或客户数据写入。
- 不把虚拟夹具写成真实销量、真实评论、真实广告、真实库存、真实供应商或真实 SEO 数据。
- 结论必须回到输入证据，缺失数据必须显式标注。

## Success Criteria

- 触发条件与 Skill 职责一致。
- 输出能被运营、SEO 或供应链团队直接复核。
- 包含证据边界和残余风险。
- validation 指向既有 success-case，不新增重复成功案例。
