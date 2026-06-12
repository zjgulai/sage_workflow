---
title: Eval Report Auto Fix Plan Acceptance Checklist
doc_type: analysis
module: lute-skills-opt
topic: eval-report-auto-fix-plan
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# Acceptance Checklist

- [x] Parses score, issues, and target score from the report fixture.
- [x] Separates auto-fixable and manual-review issues.
- [x] Blocks unapproved description changes.
- [x] States that no files were changed.
- [x] Includes backup and diff gate before execution.
- [x] Includes a retest plan.
