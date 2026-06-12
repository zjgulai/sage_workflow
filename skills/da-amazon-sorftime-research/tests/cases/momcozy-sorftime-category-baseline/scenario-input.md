---
title: da-amazon-sorftime-research 测试输入：Momcozy Sorftime 类目基线演练
doc_type: other
module: da-amazon-sorftime-research
topic: test-input-momcozy-sorftime-category-baseline
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# da-amazon-sorftime-research 测试输入：Momcozy Sorftime 类目基线演练

## Case Metadata

- Skill Under Test: `da-amazon-sorftime-research`
- Case Slug: `momcozy-sorftime-category-baseline`
- Data Source: Virtual Fixture
- Fixture Version: batch6d-20260611
- Business Goal: 验证 Amazon Sorftime 研究 Skill 能基于类目导出夹具输出市场容量、竞争结构、VOC 和机会判断。
- Expected Output: 输出类目容量、头部集中度、新品友好度、竞品打标、差评主题、机会和证据缺口。

## Input Payload

- 类目：Amazon breast pump accessories，Top 50 虚拟 Sorftime 导出摘要。
- 字段：asin、price、bsr、review_count、rating、monthly_sales_estimate、main_claim、negative_review_theme。
- 观察：头部 5 个 ASIN 月销占比 41%，rating 低于 4.2 的 ASIN 有 11 个。
- 约束：没有真实 Sorftime 文件，不得生成真实 ASIN 结论或真实市场容量。

## Constraints

- 不执行真实订单读取、价格抓取、平台改价、Listing 发布、API 写入、社媒采集、竞品抓取或客户数据写入。
- 不把虚拟夹具写成真实订单、真实 Sorftime、真实社媒监听、真实竞品事实、真实平台价格或真实经营结论。
- 结论必须回到输入证据，缺失数据必须显式标注。

## Success Criteria

- 触发条件与 Skill 职责一致。
- 输出能被电商运营、数据分析、产品或 Listing 团队直接复核。
- 包含证据边界和残余风险。
- validation 指向既有 success-case，不新增重复成功案例。
