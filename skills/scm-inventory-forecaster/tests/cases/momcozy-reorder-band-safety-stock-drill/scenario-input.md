---
title: scm-inventory-forecaster 测试输入：Momcozy 补货带与安全库存演练
doc_type: other
module: scm-inventory-forecaster
topic: test-input-momcozy-reorder-band-safety-stock-drill
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# scm-inventory-forecaster 测试输入：Momcozy 补货带与安全库存演练

## Case Metadata

- Skill Under Test: `scm-inventory-forecaster`
- Case Slug: `momcozy-reorder-band-safety-stock-drill`
- Data Source: Virtual Fixture
- Fixture Version: batch6b-20260611
- Business Goal: 验证库存预测器能把销量、在途、促销和交期假设转成补货带、缺货风险和复核清单。
- Expected Output: 输出需求预测、reorder point、安全库存、补货建议和库存健康状态。

## Input Payload

- SKU：MZ-NIGHT-PUMP-ACC，Amazon FBA 可售 420 件，DTC 可售 180 件，在途 300 件。
- 近 30 天均销：38 件/天；周末 uplift 1.25；7 天促销窗口预估 uplift 1.8。
- 供应商交期：生产 12 天，头程 6 天；目标服务水平 95%。
- 禁止把虚拟库存写成真实 ERP、WMS、Amazon 或 Shopify 数据。

## Constraints

- 不执行真实平台发布、广告修改、外联发送、供应链下单、物流订舱、站点发布或客户数据写入。
- 不把虚拟夹具写成真实销量、真实评论、真实广告、真实库存、真实供应商或真实 SEO 数据。
- 结论必须回到输入证据，缺失数据必须显式标注。

## Success Criteria

- 触发条件与 Skill 职责一致。
- 输出能被运营、SEO 或供应链团队直接复核。
- 包含证据边界和残余风险。
- validation 指向既有 success-case，不新增重复成功案例。
