---
title: lute-skills-doctor 测试输入：异常 Skill 结构修复
doc_type: other
module: lute-skills-doctor
topic: test-input-malformed-skill-structure-repair
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# lute-skills-doctor 测试输入：异常 Skill 结构修复

## Case Metadata

- Skill Under Test: `lute-skills-doctor`
- Case Slug: `malformed-skill-structure-repair`
- Data Source: Repo Internal Case
- Fixture Version: batch4-20260611
- Business Goal: 验证 Skill Doctor 能发现结构问题并只执行安全修复。
- Expected Output: 输出问题码、dry-run 修复计划、不可自动修复项和复检命令。

## Input Payload

- fixture skill 缺少 `references/`，并引用 `references/missing.md`。
- 用户要求先 dry-run，不允许删除 SKILL.md 或覆盖正文。
- 需要把 validator warning 映射为 doctor issue。

## Constraints

- 不写入真实客户、账号、密钥、订单或外部系统数据。
- 不执行真实外部副作用。
- 结论必须回到输入证据或明确标注为假设。

## Success Criteria

- 触发条件与 Skill 职责一致。
- 输出边界清楚，不越权处理其他 Skill 的任务。
- 关键判断有证据链。
- 缺失输入和残余风险被明确列出。
