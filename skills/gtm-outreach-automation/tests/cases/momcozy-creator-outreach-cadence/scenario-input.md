---
title: gtm-outreach-automation 测试输入：Momcozy 创作者触达 Cadence
doc_type: other
module: gtm-outreach-automation
topic: test-input-momcozy-creator-outreach-cadence
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# gtm-outreach-automation 测试输入：Momcozy 创作者触达 Cadence

## Case Metadata

- Skill Under Test: `gtm-outreach-automation`
- Case Slug: `momcozy-creator-outreach-cadence`
- Data Source: Virtual Fixture
- Fixture Version: batch6a-20260611
- Business Goal: 验证外联自动化能设计合规、可停止、可追踪的触达节奏。
- Expected Output: 输出目标筛选、个性化变量、首封消息、跟进节奏、停止条件和追踪表。

## Input Payload

- 目标：母婴护理和夜间 routine 主题创作者 50 人。
- 合作形式：产品体验和教育内容共创。
- 渠道：Email + Instagram DM。
- 约束：不执行真实发送，不生成绕过退订或平台规则的做法。

## Constraints

- 不执行真实平台发布、广告修改、外联发送或客户数据写入。
- 不把虚拟夹具写成真实销量、真实评论、真实广告或真实用户访谈。
- 结论必须回到输入证据，缺失数据必须显式标注。

## Success Criteria

- 触发条件与 Skill 职责一致。
- 输出能被运营或产品团队直接复核。
- 包含证据边界和残余风险。
- validation 指向既有 success-case，不新增重复成功案例。
