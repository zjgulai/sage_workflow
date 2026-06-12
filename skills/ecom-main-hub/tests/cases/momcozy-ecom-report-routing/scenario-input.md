---
title: ecom-main-hub 测试输入：Momcozy 电商报告路由演练
doc_type: other
module: ecom-main-hub
topic: test-input-momcozy-ecom-report-routing
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# ecom-main-hub 测试输入：Momcozy 电商报告路由演练

## Case Metadata

- Skill Under Test: `ecom-main-hub`
- Case Slug: `momcozy-ecom-report-routing`
- Data Source: Virtual Fixture
- Fixture Version: batch6c-20260611
- Business Goal: 验证电商主控 Hub 能按数据周期和分析目标选择日报、月报、大促或 CSV 预处理子 Skill。
- Expected Output: 输出子 Skill 路由、数据要求、执行顺序、缺失字段和证据边界。

## Input Payload

- 用户需求：我有最近 7 天 Amazon、Shopify、TikTok Shop 订单导出，想知道今天晨会该看什么。
- 数据字段：date、platform、sku、orders、revenue、refund_amount、ad_spend、inventory_on_hand。
- 问题：不确定应该做日报、周报、促销分析还是月度复盘。
- 约束：主控 Hub 不直接清洗 CSV，也不声明真实系统已读取。

## Constraints

- 不执行真实广告投放、邮件发送、外联发送、CMS 发布、实验上线、订单读取或客户数据写入。
- 不把虚拟夹具写成真实广告、真实邮件、真实订单、真实竞品事实、真实转化率或真实用户反馈。
- 结论必须回到输入证据，缺失数据必须显式标注。

## Success Criteria

- 触发条件与 Skill 职责一致。
- 输出能被营销、增长或电商运营团队直接复核。
- 包含证据边界和残余风险。
- validation 指向既有 success-case，不新增重复成功案例。
