---
title: cbec-bestseller-pattern-analyzer 测试输入：Momcozy Bestseller 模式与空位窗口演练
doc_type: other
module: cbec-bestseller-pattern-analyzer
topic: test-input-momcozy-bestseller-pattern-gap-window
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# cbec-bestseller-pattern-analyzer 测试输入：Momcozy Bestseller 模式与空位窗口演练

## Case Metadata

- Skill Under Test: `cbec-bestseller-pattern-analyzer`
- Case Slug: `momcozy-bestseller-pattern-gap-window`
- Data Source: Virtual Fixture
- Fixture Version: batch6e-20260611
- Business Goal: 验证 Bestseller 模式分析 Skill 能识别虚拟头部商品模式、空位窗口、避坑方向和验证计划。
- Expected Output: 输出 bestseller pattern、gap window、证据映射、avoid-list 和下一步验证计划。

## Input Payload

- 样本：Top 20 虚拟 Amazon breast pump accessory 商品摘要。
- 字段：价格带、主图承诺、评价主题、rating、review_count、bundle 组合和差评关键词。
- 观察：头部 SKU 多强调 cleaning ease、quiet night、portable organization。
- 约束：样本为模拟摘要，不生成真实 ASIN 事实或真实市场排名判断。

## Constraints

- 不执行真实平台读取、上架发布、供应商询价、设计交付、生产打样、商标清查、趋势预测或业务审批。
- 不把虚拟夹具写成真实市场事实、真实平台数据、真实客户证据、真实供应链能力或真实商业结论。
- 结论必须回到输入证据，缺失数据必须显式标注。

## Success Criteria

- 触发条件与 Skill 职责一致。
- 输出能被产品、品牌、选品、SEO、供应链或运营团队直接复核。
- 包含证据边界和残余风险。
- validation 指向既有 success-case，不新增重复成功案例。
