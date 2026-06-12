---
title: mkt-social-content 测试输入：Momcozy 社媒内容日历
doc_type: other
module: mkt-social-content
topic: test-input-momcozy-social-content-calendar-drill
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# mkt-social-content 测试输入：Momcozy 社媒内容日历

## Case Metadata

- Skill Under Test: `mkt-social-content`
- Case Slug: `momcozy-social-content-calendar-drill`
- Data Source: Virtual Fixture
- Fixture Version: batch6c-20260611
- Business Goal: 验证社媒内容 Skill 能按平台和主题输出自然内容日历，而不是付费广告创意。
- Expected Output: 输出 14 天内容日历、平台适配文案、短视频脚本、互动提示和 hashtag 策略。

## Input Payload

- 产品：夜间泵奶低打扰配件。
- 平台：Instagram Reels、TikTok、Facebook group post。
- 内容主题：night routine、cleanup reset、partner sleep、on-the-go packing。
- 约束：不生成付费广告预算或真实达人合作声明。

## Constraints

- 不执行真实广告投放、邮件发送、外联发送、CMS 发布、实验上线、订单读取或客户数据写入。
- 不把虚拟夹具写成真实广告、真实邮件、真实订单、真实竞品事实、真实转化率或真实用户反馈。
- 结论必须回到输入证据，缺失数据必须显式标注。

## Success Criteria

- 触发条件与 Skill 职责一致。
- 输出能被营销、增长或电商运营团队直接复核。
- 包含证据边界和残余风险。
- validation 指向既有 success-case，不新增重复成功案例。
