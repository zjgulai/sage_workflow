---
title: mkt-competitor-alternatives 测试输入：Momcozy 竞品替代定位页
doc_type: other
module: mkt-competitor-alternatives
topic: test-input-momcozy-competitor-alternative-positioning
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# mkt-competitor-alternatives 测试输入：Momcozy 竞品替代定位页

## Case Metadata

- Skill Under Test: `mkt-competitor-alternatives`
- Case Slug: `momcozy-competitor-alternative-positioning`
- Data Source: Virtual Fixture
- Fixture Version: batch6c-20260611
- Business Goal: 验证竞品替代 Skill 能输出事实边界清楚的对比矩阵、定位声明和销售话术。
- Expected Output: 输出竞品对比维度、差异化锚点、alternative-to 页面结构、异议处理和禁用声明。

## Input Payload

- 对比对象：Competitor A 注重高端智能，Competitor B 注重便携，Competitor C 注重低价。
- 自身定位：安静夜间 routine、易清洗、护理压力更低。
- 目标：准备 DTC alternative-to 内容草稿。
- 约束：竞品信息为模拟摘要，不得写成真实竞品事实或恶意贬低。

## Constraints

- 不执行真实广告投放、邮件发送、外联发送、CMS 发布、实验上线、订单读取或客户数据写入。
- 不把虚拟夹具写成真实广告、真实邮件、真实订单、真实竞品事实、真实转化率或真实用户反馈。
- 结论必须回到输入证据，缺失数据必须显式标注。

## Success Criteria

- 触发条件与 Skill 职责一致。
- 输出能被营销、增长或电商运营团队直接复核。
- 包含证据边界和残余风险。
- validation 指向既有 success-case，不新增重复成功案例。
