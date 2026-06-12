---
title: lute-skills-manage Success Case - Cross Project Skill Grouping Plan
doc_type: knowledge
module: lute-skills-manage
topic: cross-project-skill-grouping-plan
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# Success Case: Cross Project Skill Grouping Plan

## Scenario

The user has many skills and wants project-level grouping to reduce irrelevant triggers, but does not want live configuration changes.

## Success Criteria

The skill succeeds when it proposes project-specific active sets, excludes, switching policy, and guardrails while preserving plan-only status.

## Verified Output Pattern

The passing output separates `cross-border-growth`, `skill-governance`, and `frontend-build` into distinct skill sets and explicitly states that no live switch was applied.

## Evidence Boundary

This is `L2-fixture-or-dry-run` evidence for grouping-plan quality only.
