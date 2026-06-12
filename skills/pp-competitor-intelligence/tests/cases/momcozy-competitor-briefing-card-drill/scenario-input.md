---
title: pp-competitor-intelligence 测试输入：Momcozy 竞品简报卡演练
doc_type: other
module: pp-competitor-intelligence
topic: test-input-momcozy-competitor-briefing-card-drill
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# pp-competitor-intelligence 测试输入：Momcozy 竞品简报卡演练

## Case Metadata

- Skill Under Test: `pp-competitor-intelligence`
- Case Slug: `momcozy-competitor-briefing-card-drill`
- Data Source: Virtual Fixture
- Fixture Version: batch6d-20260611
- Business Goal: 验证竞品情报 Skill 能基于公开信息摘要输出竞品卡片、定位矩阵、反向洞察和应对建议。
- Expected Output: 输出分析深度、竞品档案、对比矩阵、定位空白、不可做方向和战略建议。

## Input Payload

- 竞品：Brand A 高端智能路线，Brand B 便携低价路线，Brand C 母婴护理内容路线。
- 自身：Momcozy night routine accessory，强调低打扰、易清洗和护理流程。
- 分析维度：价格带、渠道、场景定位、内容叙事、风险声明。
- 约束：竞品数据为模拟公开摘要，不得写成真实市场事实或恶意贬低。

## Constraints

- 不执行真实订单读取、价格抓取、平台改价、Listing 发布、API 写入、社媒采集、竞品抓取或客户数据写入。
- 不把虚拟夹具写成真实订单、真实 Sorftime、真实社媒监听、真实竞品事实、真实平台价格或真实经营结论。
- 结论必须回到输入证据，缺失数据必须显式标注。

## Success Criteria

- 触发条件与 Skill 职责一致。
- 输出能被电商运营、数据分析、产品或 Listing 团队直接复核。
- 包含证据边界和残余风险。
- validation 指向既有 success-case，不新增重复成功案例。
