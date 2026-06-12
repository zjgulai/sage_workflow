---
title: so-amazon-listing-optimizer 测试输入：Momcozy Listing 修复优先级队列
doc_type: other
module: so-amazon-listing-optimizer
topic: test-input-momcozy-listing-fix-priority-queue
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# so-amazon-listing-optimizer 测试输入：Momcozy Listing 修复优先级队列

## Case Metadata

- Skill Under Test: `so-amazon-listing-optimizer`
- Case Slug: `momcozy-listing-fix-priority-queue`
- Data Source: Virtual Fixture
- Fixture Version: batch6a-20260611
- Business Goal: 验证 Listing 优化器能把 VOC 和关键词约束转成可审核修复队列。
- Expected Output: 输出标题、Bullet、A+、Backend Keywords 和修复优先级。

## Input Payload

- 现有问题：标题强调功能但未说明夜间低打扰场景。
- VOC：噪音、清洗、佩戴舒适、夜间模式说明不足。
- 关键词：hands free pumping accessories、quiet breast pump accessory、night pumping routine。
- 约束：不直接改真实 Amazon Listing。

## Constraints

- 不执行真实平台发布、广告修改、外联发送或客户数据写入。
- 不把虚拟夹具写成真实销量、真实评论、真实广告或真实用户访谈。
- 结论必须回到输入证据，缺失数据必须显式标注。

## Success Criteria

- 触发条件与 Skill 职责一致。
- 输出能被运营或产品团队直接复核。
- 包含证据边界和残余风险。
- validation 指向既有 success-case，不新增重复成功案例。
