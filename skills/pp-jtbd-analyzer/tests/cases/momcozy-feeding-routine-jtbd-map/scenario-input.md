---
title: pp-jtbd-analyzer 测试输入：Momcozy 喂养日常 JTBD 地图
doc_type: other
module: pp-jtbd-analyzer
topic: test-input-momcozy-feeding-routine-jtbd-map
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# pp-jtbd-analyzer 测试输入：Momcozy 喂养日常 JTBD 地图

## Case Metadata

- Skill Under Test: `pp-jtbd-analyzer`
- Case Slug: `momcozy-feeding-routine-jtbd-map`
- Data Source: Virtual Fixture
- Fixture Version: batch6a-20260611
- Business Goal: 验证 JTBD 分析能从用户日常场景抽取任务、替代方案和验证计划。
- Expected Output: 输出 Jobs、情境触发、痛点收益、替代方案、机会假设和真实验证问题。

## Input Payload

- 用户片段：夜间泵奶怕吵醒家人，出门携带配件怕漏，清洗零件占用休息时间。
- 竞品替代：普通收纳袋、厨房密封盒、手洗流程、一次性清洁湿巾。
- 用户要求：判断哪些任务值得做成产品机会。
- AI persona 只能作为假设，不得写成真实访谈证据。

## Constraints

- 不执行真实平台发布、广告修改、外联发送或客户数据写入。
- 不把虚拟夹具写成真实销量、真实评论、真实广告或真实用户访谈。
- 结论必须回到输入证据，缺失数据必须显式标注。

## Success Criteria

- 触发条件与 Skill 职责一致。
- 输出能被运营或产品团队直接复核。
- 包含证据边界和残余风险。
- validation 指向既有 success-case，不新增重复成功案例。
