---
title: ecom-daily-report 测试输入：Momcozy 日常经营快照
doc_type: other
module: ecom-daily-report
topic: test-input-momcozy-daily-ops-snapshot
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# ecom-daily-report 测试输入：Momcozy 日常经营快照

## Case Metadata

- Skill Under Test: `ecom-daily-report`
- Case Slug: `momcozy-daily-ops-snapshot`
- Data Source: Virtual Fixture
- Fixture Version: batch6c-20260611
- Business Goal: 验证电商日报 Skill 能基于 1-7 天订单摘要输出关键指标、异常预警和晨会动作。
- Expected Output: 输出销售额、订单量、客单价、平台/SKU 排名、异常提醒和下一步动作。

## Input Payload

- 日期：2026-06-10，平台：Amazon、Shopify、TikTok Shop。
- 虚拟汇总：总收入 $18,420，订单 462，退款 $620，广告花费 $2,900。
- 昨日对比：收入 $15,800，订单 410，退款 $380，广告花费 $2,700。
- 异常：SKU MZ-NIGHT-PUMP-ACC 在 TikTok Shop 转化高但库存只剩 36 件。

## Constraints

- 不执行真实广告投放、邮件发送、外联发送、CMS 发布、实验上线、订单读取或客户数据写入。
- 不把虚拟夹具写成真实广告、真实邮件、真实订单、真实竞品事实、真实转化率或真实用户反馈。
- 结论必须回到输入证据，缺失数据必须显式标注。

## Success Criteria

- 触发条件与 Skill 职责一致。
- 输出能被营销、增长或电商运营团队直接复核。
- 包含证据边界和残余风险。
- validation 指向既有 success-case，不新增重复成功案例。
