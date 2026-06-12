---
title: mkt-email-sequence 测试输入：Momcozy 购买后留存邮件流
doc_type: other
module: mkt-email-sequence
topic: test-input-momcozy-post-purchase-retention-flow
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# mkt-email-sequence 测试输入：Momcozy 购买后留存邮件流

## Case Metadata

- Skill Under Test: `mkt-email-sequence`
- Case Slug: `momcozy-post-purchase-retention-flow`
- Data Source: Virtual Fixture
- Fixture Version: batch6c-20260611
- Business Goal: 验证邮件序列 Skill 能设计电商留存自动化流程，并与冷邮件外联清晰区分。
- Expected Output: 输出邮件流程、触发条件、发送间隔、主题行、正文摘要、A/B 测试和退订边界。

## Input Payload

- 场景：用户购买 Momcozy 夜间泵奶配件后的 21 天留存教育。
- 目标：减少使用困惑、促进配件组合复购、收集 FAQ 和评论反馈。
- 品牌语调：calm, practical, confidence-building。
- 约束：不发送真实邮件，不绕过退订或同意要求。

## Constraints

- 不执行真实广告投放、邮件发送、外联发送、CMS 发布、实验上线、订单读取或客户数据写入。
- 不把虚拟夹具写成真实广告、真实邮件、真实订单、真实竞品事实、真实转化率或真实用户反馈。
- 结论必须回到输入证据，缺失数据必须显式标注。

## Success Criteria

- 触发条件与 Skill 职责一致。
- 输出能被营销、增长或电商运营团队直接复核。
- 包含证据边界和残余风险。
- validation 指向既有 success-case，不新增重复成功案例。
