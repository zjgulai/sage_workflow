---
title: pp-product-research-matrix 测试输入：Momcozy 选品评分矩阵演练
doc_type: other
module: pp-product-research-matrix
topic: test-input-momcozy-product-selection-scorecard-drill
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# pp-product-research-matrix 测试输入：Momcozy 选品评分矩阵演练

## Case Metadata

- Skill Under Test: `pp-product-research-matrix`
- Case Slug: `momcozy-product-selection-scorecard-drill`
- Data Source: Virtual Fixture
- Fixture Version: batch6a-20260611
- Business Goal: 验证选品矩阵能把多个候选方向压缩成可解释优先级，而不是只给主观推荐。
- Expected Output: 输出评分矩阵、权重假设、Go/Watch/Hold 队列和缺失数据清单。

## Input Payload

- 候选方向：便携奶瓶清洗包、夜间泵奶降噪配件、产后外出保温收纳套。
- 维度权重：需求强度 30%，竞争空白 25%，利润弹性 20%，品牌协同 15%，履约风险 10%。
- 已有证据：Momcozy 适合围绕 postpartum routine、低压力护理和外出场景延展。
- 禁止用未给出的真实销量、毛利或竞品排名冒充事实。

## Constraints

- 不执行真实平台发布、广告修改、外联发送或客户数据写入。
- 不把虚拟夹具写成真实销量、真实评论、真实广告或真实用户访谈。
- 结论必须回到输入证据，缺失数据必须显式标注。

## Success Criteria

- 触发条件与 Skill 职责一致。
- 输出能被运营或产品团队直接复核。
- 包含证据边界和残余风险。
- validation 指向既有 success-case，不新增重复成功案例。
