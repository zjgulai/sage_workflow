---
title: so-multi-platform-listing-generator 测试输入：Momcozy Amazon 与 Shopify Listing 适配演练
doc_type: other
module: so-multi-platform-listing-generator
topic: test-input-momcozy-amazon-shopify-listing-adaptation
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# so-multi-platform-listing-generator 测试输入：Momcozy Amazon 与 Shopify Listing 适配演练

## Case Metadata

- Skill Under Test: `so-multi-platform-listing-generator`
- Case Slug: `momcozy-amazon-shopify-listing-adaptation`
- Data Source: Virtual Fixture
- Fixture Version: batch6d-20260611
- Business Goal: 验证多平台 Listing 生成 Skill 能从统一产品信息生成 Amazon 与 Shopify 的差异化上架内容。
- Expected Output: 输出 Amazon 标题/卖点/描述、Shopify 产品页结构、平台差异说明和发布前检查清单。

## Input Payload

- 产品：Momcozy night pumping accessory，核心卖点 quiet support、quick cleanup、organized carry。
- 平台：Amazon、Shopify。
- 品牌语调：calm, practical, confidence-building。
- 约束：不发布真实 Listing，不声称平台审核已通过，不伪造评论或销量。

## Constraints

- 不执行真实订单读取、价格抓取、平台改价、Listing 发布、API 写入、社媒采集、竞品抓取或客户数据写入。
- 不把虚拟夹具写成真实订单、真实 Sorftime、真实社媒监听、真实竞品事实、真实平台价格或真实经营结论。
- 结论必须回到输入证据，缺失数据必须显式标注。

## Success Criteria

- 触发条件与 Skill 职责一致。
- 输出能被电商运营、数据分析、产品或 Listing 团队直接复核。
- 包含证据边界和残余风险。
- validation 指向既有 success-case，不新增重复成功案例。
