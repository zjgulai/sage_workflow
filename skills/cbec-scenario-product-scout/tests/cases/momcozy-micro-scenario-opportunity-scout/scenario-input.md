---
title: cbec-scenario-product-scout 测试输入：Momcozy 微场景机会扫描演练
doc_type: other
module: cbec-scenario-product-scout
topic: test-input-momcozy-micro-scenario-opportunity-scout
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# cbec-scenario-product-scout 测试输入：Momcozy 微场景机会扫描演练

## Case Metadata

- Skill Under Test: `cbec-scenario-product-scout`
- Case Slug: `momcozy-micro-scenario-opportunity-scout`
- Data Source: Virtual Fixture
- Fixture Version: batch6e-20260611
- Business Goal: 验证场景选品 Skill 能输出微场景机会、用户痛点、产品点子、证据缺口和优先级。
- Expected Output: 输出 opportunity list、user pain、product idea、evidence gap、priority 和下一步补证。

## Input Payload

- 场景池：night pumping、travel pumping、workday pumping、shared nursery storage。
- 痛点摘要：半夜找不到配件、清洗后晾干混乱、外出携带不卫生、家人协作不清晰。
- 约束：虚拟 VOC，不声称真实客户需求已验证。
- 目标：形成机会扫描，而不是直接立项。

## Constraints

- 不执行真实平台读取、上架发布、供应商询价、设计交付、生产打样、商标清查、趋势预测或业务审批。
- 不把虚拟夹具写成真实市场事实、真实平台数据、真实客户证据、真实供应链能力或真实商业结论。
- 结论必须回到输入证据，缺失数据必须显式标注。

## Success Criteria

- 触发条件与 Skill 职责一致。
- 输出能被产品、品牌、选品、SEO、供应链或运营团队直接复核。
- 包含证据边界和残余风险。
- validation 指向既有 success-case，不新增重复成功案例。
