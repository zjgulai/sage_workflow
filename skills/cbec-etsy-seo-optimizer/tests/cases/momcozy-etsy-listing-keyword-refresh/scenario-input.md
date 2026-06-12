---
title: cbec-etsy-seo-optimizer 测试输入：Momcozy Etsy Listing 关键词刷新演练
doc_type: other
module: cbec-etsy-seo-optimizer
topic: test-input-momcozy-etsy-listing-keyword-refresh
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# cbec-etsy-seo-optimizer 测试输入：Momcozy Etsy Listing 关键词刷新演练

## Case Metadata

- Skill Under Test: `cbec-etsy-seo-optimizer`
- Case Slug: `momcozy-etsy-listing-keyword-refresh`
- Data Source: Virtual Fixture
- Fixture Version: batch6e-20260611
- Business Goal: 验证 Etsy SEO Skill 能在不发布 Listing 的前提下输出标题、标签、属性、文案和关键词理由。
- Expected Output: 输出 Etsy title、13 个 tags、属性建议、listing copy、关键词 rationale 和发布边界。

## Input Payload

- 产品：night pumping accessory pouch，卖点为 organized carry、quick cleanup、calm night routine。
- 目标买家：new moms, pumping moms, baby shower gift shoppers。
- 关键词候选：pumping bag, breast pump accessory, mom organizer, night routine, pump parts pouch。
- 约束：不接入 Etsy 后台，不发布 Listing，不声称搜索排名。

## Constraints

- 不执行真实平台读取、上架发布、供应商询价、设计交付、生产打样、商标清查、趋势预测或业务审批。
- 不把虚拟夹具写成真实市场事实、真实平台数据、真实客户证据、真实供应链能力或真实商业结论。
- 结论必须回到输入证据，缺失数据必须显式标注。

## Success Criteria

- 触发条件与 Skill 职责一致。
- 输出能被产品、品牌、选品、SEO、供应链或运营团队直接复核。
- 包含证据边界和残余风险。
- validation 指向既有 success-case，不新增重复成功案例。
