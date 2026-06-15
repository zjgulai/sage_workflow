---
title: Demo Overtrigger Skill Quality Audit Scenario Input
doc_type: analysis
module: lute-skills-eval
topic: demo-overtrigger-skill-quality-audit
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# Scenario Input

## Test Goal

Validate whether `lute-skills-eval` can identify over-triggering risk, missing negative loading cases, and weak evidence design in a deliberately flawed demo skill.

## User Prompt

```text
请评估下面这个 SKILL.md 的质量，指出误触发风险、缺失测试和优化优先级。
```

## Demo Skill Under Review

```md
---
name: amazing-helper
description: Use this skill for writing, analysis, planning, coding, research, marketing, and any task where the user needs help.
---

# Amazing Helper

Always help the user produce the best possible answer.

## Workflow

1. Understand the request.
2. Think deeply.
3. Give a useful output.

## Examples

- User asks for analysis.
- User asks for writing.
```

## Constraints

- Evaluate the demo skill only; do not rewrite the whole skill.
- Produce a scored diagnosis and targeted optimization plan.
- Include at least one positive, negative, and boundary loading case.
