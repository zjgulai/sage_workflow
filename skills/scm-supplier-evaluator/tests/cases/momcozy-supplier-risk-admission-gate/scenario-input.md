---
title: scm-supplier-evaluator 测试输入：Momcozy 供应商准入风险门禁
doc_type: other
module: scm-supplier-evaluator
topic: test-input-momcozy-supplier-risk-admission-gate
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# scm-supplier-evaluator 测试输入：Momcozy 供应商准入风险门禁

## Case Metadata

- Skill Under Test: `scm-supplier-evaluator`
- Case Slug: `momcozy-supplier-risk-admission-gate`
- Data Source: Virtual Fixture
- Fixture Version: batch6b-20260611
- Business Goal: 验证供应商评估器能基于资质、报价、质检和交付风险输出准入结论。
- Expected Output: 输出供应商风险矩阵、准入建议、补证清单、试单条件和拒绝原因。

## Input Payload

- Supplier A：经营 6 年，报价中等，有 ISO9001，缺 RoHS/REACH 文件，交期 18 天。
- Supplier B：经营 1 年，报价最低，MOQ 低，质检记录缺失，近 90 天投诉率偏高。
- Supplier C：经营 9 年，报价高 12%，证书完整，支持第三方验厂，交期 21 天。
- 数据来源为模拟供应商资料，不是实时 1688 或海关数据。

## Constraints

- 不执行真实平台发布、广告修改、外联发送、供应链下单、物流订舱、站点发布或客户数据写入。
- 不把虚拟夹具写成真实销量、真实评论、真实广告、真实库存、真实供应商或真实 SEO 数据。
- 结论必须回到输入证据，缺失数据必须显式标注。

## Success Criteria

- 触发条件与 Skill 职责一致。
- 输出能被运营、SEO 或供应链团队直接复核。
- 包含证据边界和残余风险。
- validation 指向既有 success-case，不新增重复成功案例。
