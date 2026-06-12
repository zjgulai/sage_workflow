---
title: lute-skills-creator 测试输入：先失败测试的 Skill 设计
doc_type: other
module: lute-skills-creator
topic: test-input-failing-test-first-skill-design
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# lute-skills-creator 测试输入：先失败测试的 Skill 设计

## Case Metadata

- Skill Under Test: `lute-skills-creator`
- Case Slug: `failing-test-first-skill-design`
- Data Source: Repo Internal Case
- Fixture Version: batch4-20260611
- Business Goal: 验证 Skill 创建工具能先证明普通模型会失败，再设计 Skill。
- Expected Output: 输出基线失败、positive/negative/boundary eval、最小 Skill 范围和发布门禁。

## Input Payload

- 用户想创建一个 `daily-ops-report` Skill，但只提供了泛泛目标。
- 要求不要先写完整 Skill，先证明没有 Skill 时会失败。
- 需要符合 Iron Law Testing 与 CSO 优化原则。

## Constraints

- 不写入真实客户、账号、密钥、订单或外部系统数据。
- 不执行真实外部副作用。
- 结论必须回到输入证据或明确标注为假设。

## Success Criteria

- 触发条件与 Skill 职责一致。
- 输出边界清楚，不越权处理其他 Skill 的任务。
- 关键判断有证据链。
- 缺失输入和残余风险被明确列出。
