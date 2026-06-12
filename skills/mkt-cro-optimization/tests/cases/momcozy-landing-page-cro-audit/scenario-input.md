---
title: mkt-cro-optimization 测试输入：Momcozy 落地页 CRO 审计
doc_type: other
module: mkt-cro-optimization
topic: test-input-momcozy-landing-page-cro-audit
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# mkt-cro-optimization 测试输入：Momcozy 落地页 CRO 审计

## Case Metadata

- Skill Under Test: `mkt-cro-optimization`
- Case Slug: `momcozy-landing-page-cro-audit`
- Data Source: Virtual Fixture
- Fixture Version: batch6c-20260611
- Business Goal: 验证 CRO Skill 能基于页面和漏斗假设输出优先级、实验方案和复测口径。
- Expected Output: 输出 LIFT 诊断、P0/P1/P2 优化队列、A/B 测试假设、指标和残余风险。

## Input Payload

- 页面：DTC 夜间泵奶配件落地页草稿。
- 模拟数据：移动端 CVR 1.4%，桌面 CVR 2.7%，加购到结账流失 42%。
- 已知问题：首屏 CTA 模糊，FAQ 太靠后，清洗步骤缺图，移动端按钮小。
- 约束：不声明真实实验已运行或转化率已提升。

## Constraints

- 不执行真实广告投放、邮件发送、外联发送、CMS 发布、实验上线、订单读取或客户数据写入。
- 不把虚拟夹具写成真实广告、真实邮件、真实订单、真实竞品事实、真实转化率或真实用户反馈。
- 结论必须回到输入证据，缺失数据必须显式标注。

## Success Criteria

- 触发条件与 Skill 职责一致。
- 输出能被营销、增长或电商运营团队直接复核。
- 包含证据边界和残余风险。
- validation 指向既有 success-case，不新增重复成功案例。
