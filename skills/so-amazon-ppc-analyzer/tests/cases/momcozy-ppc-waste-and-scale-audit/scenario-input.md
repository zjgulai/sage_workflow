---
title: so-amazon-ppc-analyzer 测试输入：Momcozy PPC 浪费与扩量审计
doc_type: other
module: so-amazon-ppc-analyzer
topic: test-input-momcozy-ppc-waste-and-scale-audit
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# so-amazon-ppc-analyzer 测试输入：Momcozy PPC 浪费与扩量审计

## Case Metadata

- Skill Under Test: `so-amazon-ppc-analyzer`
- Case Slug: `momcozy-ppc-waste-and-scale-audit`
- Data Source: Virtual Fixture
- Fixture Version: batch6a-20260611
- Business Goal: 验证 PPC 分析器能把搜索词和预算问题转成 P0/P1/P2 操作队列。
- Expected Output: 输出健康评分、浪费词、高绩效词、否定词候选、预算重分配和禁止声明。

## Input Payload

- 虚拟 Search Term 摘要：generic pump accessories spend $900 orders 0；quiet pumping accessory spend $180 sales $720；brand misspellings spend $120 sales $90。
- 目标 ACoS：35%。
- 预算限制：每日 $500。
- 约束：不直接暂停广告、不直接添加否定词、不声称真实账户已优化。

## Constraints

- 不执行真实平台发布、广告修改、外联发送或客户数据写入。
- 不把虚拟夹具写成真实销量、真实评论、真实广告或真实用户访谈。
- 结论必须回到输入证据，缺失数据必须显式标注。

## Success Criteria

- 触发条件与 Skill 职责一致。
- 输出能被运营或产品团队直接复核。
- 包含证据边界和残余风险。
- validation 指向既有 success-case，不新增重复成功案例。
