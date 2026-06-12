---
title: cbec-product-attribute-analyzer 测试输入：Momcozy 属性缺口地图演练
doc_type: other
module: cbec-product-attribute-analyzer
topic: test-input-momcozy-attribute-gap-map
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# cbec-product-attribute-analyzer 测试输入：Momcozy 属性缺口地图演练

## Case Metadata

- Skill Under Test: `cbec-product-attribute-analyzer`
- Case Slug: `momcozy-attribute-gap-map`
- Data Source: Virtual Fixture
- Fixture Version: batch6e-20260611
- Business Goal: 验证产品属性分析 Skill 能输出属性 taxonomy、缺失字段、平台映射和合规风险。
- Expected Output: 输出属性分类、缺失属性、Amazon/Etsy/Shopify 映射、合规风险和补采清单。

## Input Payload

- 产品：pump parts organizer pouch，已有字段为材质、尺寸、颜色、适配场景和清洗方式。
- 缺口：未明确耐温、无 BPA claim 证据、无兼容型号范围、无重量字段。
- 平台：Amazon、Etsy、Shopify。
- 约束：不伪造认证和兼容性，不自动补外部事实。

## Constraints

- 不执行真实平台读取、上架发布、供应商询价、设计交付、生产打样、商标清查、趋势预测或业务审批。
- 不把虚拟夹具写成真实市场事实、真实平台数据、真实客户证据、真实供应链能力或真实商业结论。
- 结论必须回到输入证据，缺失数据必须显式标注。

## Success Criteria

- 触发条件与 Skill 职责一致。
- 输出能被产品、品牌、选品、SEO、供应链或运营团队直接复核。
- 包含证据边界和残余风险。
- validation 指向既有 success-case，不新增重复成功案例。
