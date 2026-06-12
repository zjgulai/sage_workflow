---
title: mkt-cold-email 测试输入：Momcozy 合作伙伴冷邮件序列
doc_type: other
module: mkt-cold-email
topic: test-input-momcozy-partner-cold-email-sequence
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# mkt-cold-email 测试输入：Momcozy 合作伙伴冷邮件序列

## Case Metadata

- Skill Under Test: `mkt-cold-email`
- Case Slug: `momcozy-partner-cold-email-sequence`
- Data Source: Virtual Fixture
- Fixture Version: batch6c-20260611
- Business Goal: 验证冷邮件 Skill 能生成 B2B 合作外联和跟进序列，并保持 no-send 证据边界。
- Expected Output: 输出目标筛选、首封邮件、跟进节奏、回复模板、停止条件和合规提示。

## Input Payload

- 目标对象：母婴内容合作伙伴、产后护理课程方、baby registry 内容编辑。
- 外联目的：探索教育内容共创和资源页合作。
- 价值主张：提供夜间泵奶 routine 教育内容和清洗指南素材。
- 约束：不执行真实发送，不采集真实邮箱，不绕过退订或平台规则。

## Constraints

- 不执行真实广告投放、邮件发送、外联发送、CMS 发布、实验上线、订单读取或客户数据写入。
- 不把虚拟夹具写成真实广告、真实邮件、真实订单、真实竞品事实、真实转化率或真实用户反馈。
- 结论必须回到输入证据，缺失数据必须显式标注。

## Success Criteria

- 触发条件与 Skill 职责一致。
- 输出能被营销、增长或电商运营团队直接复核。
- 包含证据边界和残余风险。
- validation 指向既有 success-case，不新增重复成功案例。
