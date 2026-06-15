---
title: cbec-product-data-analyzer 测试输入：Momcozy 产品数据质量简报演练
doc_type: other
module: cbec-product-data-analyzer
topic: test-input-momcozy-product-data-quality-brief
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# cbec-product-data-analyzer 测试输入：Momcozy 产品数据质量简报演练

## Case Metadata

- Skill Under Test: `cbec-product-data-analyzer`
- Case Slug: `momcozy-product-data-quality-brief`
- Data Source: Virtual Fixture
- Fixture Version: batch6e-20260611
- Business Goal: 验证产品数据分析 Skill 能输出质量评分、字段异常、SKU 分组和清洗优先级。
- Expected Output: 输出 product data quality score、字段异常、SKU grouping、清理优先级和风险边界。

## Input Payload

- 样本：12 个虚拟 SKU，包含 accessory pouch、replacement parts、bundle pack。
- 异常：3 个 SKU 缺尺寸，2 个 SKU title 与 category 不一致，4 个 SKU 缺 claim evidence。
- 字段：sku、title、category、material、dimensions、color、claims、platform_status。
- 约束：不读取真实 PIM，不覆盖正式商品数据。

## Constraints

- 不执行真实平台读取、上架发布、供应商询价、设计交付、生产打样、商标清查、趋势预测或业务审批。
- 不把虚拟夹具写成真实市场事实、真实平台数据、真实客户证据、真实供应链能力或真实商业结论。
- 结论必须回到输入证据，缺失数据必须显式标注。

## Success Criteria

- 触发条件与 Skill 职责一致。
- 输出能被产品、品牌、选品、SEO、供应链或运营团队直接复核。
- 包含证据边界和残余风险。
- validation 指向既有 success-case，不新增重复成功案例。
