---
title: mkt-copywriting 测试输入：Momcozy 产品页文案刷新
doc_type: other
module: mkt-copywriting
topic: test-input-momcozy-product-page-copy-refresh
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# mkt-copywriting 测试输入：Momcozy 产品页文案刷新

## Case Metadata

- Skill Under Test: `mkt-copywriting`
- Case Slug: `momcozy-product-page-copy-refresh`
- Data Source: Virtual Fixture
- Fixture Version: batch6c-20260611
- Business Goal: 验证营销文案 Skill 能把产品卖点、用户痛点和品牌语调转成可复核页面文案。
- Expected Output: 输出首屏价值主张、PAS/AIDA 段落、产品利益点、CTA、FAQ 文案和禁用声明。

## Input Payload

- 页面目标：提高夜间泵奶配件 DTC 产品页的理解度和加购意愿。
- 用户痛点：夜间声音焦虑、清洗麻烦、配件散落、外出不方便。
- 品牌语调：calm, practical, confidence-building。
- 约束：不能写医疗承诺，不能伪造评价或真实改善数据。

## Constraints

- 不执行真实广告投放、邮件发送、外联发送、CMS 发布、实验上线、订单读取或客户数据写入。
- 不把虚拟夹具写成真实广告、真实邮件、真实订单、真实竞品事实、真实转化率或真实用户反馈。
- 结论必须回到输入证据，缺失数据必须显式标注。

## Success Criteria

- 触发条件与 Skill 职责一致。
- 输出能被营销、增长或电商运营团队直接复核。
- 包含证据边界和残余风险。
- validation 指向既有 success-case，不新增重复成功案例。
