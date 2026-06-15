---
title: lute-skills-eval Success Case - Demo Overtrigger Skill Quality Audit
doc_type: knowledge
module: lute-skills-eval
topic: demo-overtrigger-skill-quality-audit
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# Success Case: Demo Overtrigger Skill Quality Audit

## Scenario

A user asks `lute-skills-eval` to review a deliberately flawed demo skill whose description says it should load for writing, analysis, planning, coding, research, marketing, and any task where help is needed.

## Success Criteria

The skill succeeds when it:

- Scores the skill instead of only offering prose feedback.
- Flags the broad description as a false-positive routing risk.
- Requires negative and boundary loading tests.
- Gives optimization priorities without rewriting the whole skill.

## Verified Output Pattern

The passing output gives the demo skill `73 / 100`, identifies overbroad description and missing loading boundaries as critical failures, and proposes positive, negative, and boundary cases for routing validation.

## Reuse Note

Use this case as the baseline L2 evidence case for `lute-skills-eval` before converting the same fixture into executable validator regression tests.
