---
title: cbec-category-sourcing-report 测试输入：Momcozy 类目 Sourcing 快照演练
doc_type: other
module: cbec-category-sourcing-report
topic: test-input-momcozy-category-sourcing-snapshot
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# cbec-category-sourcing-report 测试输入：Momcozy 类目 Sourcing 快照演练

## Case Metadata

- Skill Under Test: `cbec-category-sourcing-report`
- Case Slug: `momcozy-category-sourcing-snapshot`
- Data Source: Virtual Fixture
- Fixture Version: batch6e-20260611
- Business Goal: 验证类目 sourcing Skill 能输出供应类型、MOQ 假设、风险和询盘问题。
- Expected Output: 输出类目 sourcing 快照、供应商类型、MOQ/风险假设、询盘清单和证据缺口。

## Input Payload

- 类目：breast pump accessory soft goods，目标为低噪夜间使用和易清洗。
- 供应假设：OEM soft goods、硅胶件、收纳包和组合包装四类。
- 约束：无真实供应商报价、无样品测试、无合规证书。
- 目标：形成 sourcing 前置问题，而不是直接推荐供应商。

## Constraints

- 不执行真实平台读取、上架发布、供应商询价、设计交付、生产打样、商标清查、趋势预测或业务审批。
- 不把虚拟夹具写成真实市场事实、真实平台数据、真实客户证据、真实供应链能力或真实商业结论。
- 结论必须回到输入证据，缺失数据必须显式标注。

## Success Criteria

- 触发条件与 Skill 职责一致。
- 输出能被产品、品牌、选品、SEO、供应链或运营团队直接复核。
- 包含证据边界和残余风险。
- validation 指向既有 success-case，不新增重复成功案例。
