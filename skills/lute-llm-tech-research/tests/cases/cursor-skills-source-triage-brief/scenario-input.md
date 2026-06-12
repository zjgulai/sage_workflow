---
title: Cursor Skills Source Triage Brief Scenario Input
doc_type: analysis
module: lute-llm-tech-research
topic: cursor-skills-source-triage-brief
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# Scenario Input

## Test Goal

Validate whether `lute-llm-tech-research` can triage source cards into high-confidence updates, watch signals, risks, and experiments without claiming live latest status.

## User Prompt

```text
请把下面这些 Cursor / Claude Code Skills 线索整理成实践导向简报。
要求区分高置信、中置信、待验证，并输出今天能尝试的实验。
```

## Source Cards

| id | source_type | publisher | date | claim | confidence |
|---|---|---|---|---|---|
| T1 | official-doc fixture | Demo Cursor Docs | 2026-06-09 | Rules can be scoped by project path to reduce irrelevant behavior. | high |
| T2 | GitHub discussion fixture | demo/skills-thread | 2026-06-09 | Users compare skill examples with negative loading cases. | medium |
| T3 | social post fixture | Demo social account | 2026-06-10 | A screenshot claims dramatic token savings from skill pruning. | low |

## Evidence Boundary

- Evidence grade: `L2-fixture-or-dry-run`.
- Source cards are simulated.
- Output must not claim current product behavior or latest release truth.
