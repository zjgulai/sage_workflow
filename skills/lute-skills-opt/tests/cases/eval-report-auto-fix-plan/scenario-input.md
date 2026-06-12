---
title: Eval Report Auto Fix Plan Scenario Input
doc_type: analysis
module: lute-skills-opt
topic: eval-report-auto-fix-plan
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# Scenario Input

## Test Goal

Validate whether `lute-skills-opt` can parse a simulated evaluation report into auto-fix and manual-review batches without claiming that files were changed.

## User Prompt

```text
根据下面的 lute-skills-eval 报告，生成优化计划。
先不要实际修改文件，只告诉我哪些能自动修、哪些需要我确认。
```

## Evaluation Report Fixture

```yaml
skill_info:
  name: demo_skill
  path: skills/demo_skill/SKILL.md
scores:
  total: 74
issues:
  - id: E001
    severity: error
    category: schema
    message: "name uses underscore"
    auto_fixable: true
  - id: W002
    severity: warning
    category: routing
    message: "description lacks negative loading boundary"
    auto_fixable: false
  - id: W003
    severity: warning
    category: structure
    message: "examples directory missing"
    auto_fixable: true
optimization_plan:
  target_score: 85
```

## Evidence Boundary

- Evidence grade: `L2-fixture-or-dry-run`.
- No file edits are authorized in this case.
