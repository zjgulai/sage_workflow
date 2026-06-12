---
title: scm-logistics-tracker 测试输入：Momcozy 物流异常队列分诊
doc_type: other
module: scm-logistics-tracker
topic: test-input-momcozy-shipment-exception-triage
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# scm-logistics-tracker 测试输入：Momcozy 物流异常队列分诊

## Case Metadata

- Skill Under Test: `scm-logistics-tracker`
- Case Slug: `momcozy-shipment-exception-triage`
- Data Source: Virtual Fixture
- Fixture Version: batch6b-20260611
- Business Goal: 验证物流追踪器能把多票 shipment 状态转成异常优先级、责任人和下一步动作。
- Expected Output: 输出 shipment status、exception queue、ETA risk、owner 和 follow-up cadence。

## Input Payload

- Shipment A：MZ2406-A，Ningbo departed，ETA 2026-06-25，状态正常。
- Shipment B：MZ2406-B，US customs hold 48 小时，缺材质说明。
- Shipment C：MZ2406-C，LA carrier delayed 3 天，FBA appointment 未确认。
- Shipment D：MZ2406-D，delivered，POD 已收到。

## Constraints

- 不执行真实平台发布、广告修改、外联发送、供应链下单、物流订舱、站点发布或客户数据写入。
- 不把虚拟夹具写成真实销量、真实评论、真实广告、真实库存、真实供应商或真实 SEO 数据。
- 结论必须回到输入证据，缺失数据必须显式标注。

## Success Criteria

- 触发条件与 Skill 职责一致。
- 输出能被运营、SEO 或供应链团队直接复核。
- 包含证据边界和残余风险。
- validation 指向既有 success-case，不新增重复成功案例。
