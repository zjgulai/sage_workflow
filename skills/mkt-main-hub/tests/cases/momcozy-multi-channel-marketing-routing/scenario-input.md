---
title: mkt-main-hub 测试输入：Momcozy 多渠道营销路由演练
doc_type: other
module: mkt-main-hub
topic: test-input-momcozy-multi-channel-marketing-routing
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# mkt-main-hub 测试输入：Momcozy 多渠道营销路由演练

## Case Metadata

- Skill Under Test: `mkt-main-hub`
- Case Slug: `momcozy-multi-channel-marketing-routing`
- Data Source: Virtual Fixture
- Fixture Version: batch6c-20260611
- Business Goal: 验证营销主控 Hub 能把宽泛营销需求拆成广告、社媒、邮件、CRO 和竞品定位子任务。
- Expected Output: 输出子 Skill 路由、执行顺序、输入缺口、交付清单和证据边界。

## Input Payload

- 用户需求：为 Momcozy 夜间泵奶配件规划 30 天多渠道营销执行。
- 已知资产：产品卖点、品牌语调、DTC 页面草稿、Amazon Listing 草稿。
- 渠道范围：Meta/TikTok 广告、Organic social、Email retention、Landing page CRO、竞品替代话术。
- 约束：主控 Hub 只做路由和编排，不代替子 Skill 输出完整文案包。

## Constraints

- 不执行真实广告投放、邮件发送、外联发送、CMS 发布、实验上线、订单读取或客户数据写入。
- 不把虚拟夹具写成真实广告、真实邮件、真实订单、真实竞品事实、真实转化率或真实用户反馈。
- 结论必须回到输入证据，缺失数据必须显式标注。

## Success Criteria

- 触发条件与 Skill 职责一致。
- 输出能被营销、增长或电商运营团队直接复核。
- 包含证据边界和残余风险。
- validation 指向既有 success-case，不新增重复成功案例。
