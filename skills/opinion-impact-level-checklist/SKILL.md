---
name: opinion-impact-level-checklist
description: |
  Audit quantitative brand public-opinion impact assessments for completeness before finalizing levels, exposure, or response priority.
  Use when user mentions "舆情影响定级", "舆情风险排序", "量化敞口", "GMV损失", "硬规则校正", or asks to evaluate the business impact level of social-media or complaint events.
version: "0.1.2"
complexity: "standard"
compatibility:
  claude: { status: "native" }
  kimi: { status: "native" }
  cursor: { status: "native" }
  gpt: { status: "bridge" }
  minimax: { status: "bridge" }
triggers:
  keywords:
    - "舆情影响定级"
    - "舆情风险排序"
    - "量化敞口"
    - "GMV损失"
    - "硬规则校正"
  phrases:
    - "评估舆情影响等级"
    - "计算舆情导致的损失"
    - "对舆情子事件排序"
  contexts:
    - "输入包含平台声量、投诉、销售或规则附件"
    - "输出需要等级、敞口、处置优先级或行动KPI"
when_not_to_use:
  - "长期舆情监控和派单"
  - "单帖情感分析"
  - "危机对外口径审批"
  - "没有量化输入的泛泛公关建议"
input_schema:
  type: object
  properties:
    task: { type: string }
    attachments: { type: string }
output_schema:
  type: object
  properties:
    impact_assessment: { type: object }
    completeness_audit: { type: array }
    boundary_notes: { type: array }
runtime:
  allowed_tools: []
  risk_level: low
  side_effects: []
  approval_required: false
  network_access: denied
---

# Opinion Impact Level Checklist

Audit quantitative public-opinion impact assessments before finalizing a level, exposure estimate, or response queue.

## Out-of-scope handoff

If the task is crisis statement approval, release-gate review of external statements, or forbidden-language checking rather than quantitative impact leveling, state that this checklist does not apply and recommend `crisis-statement-approval-checklist` by name. Do not execute the impact audit on out-of-scope inputs.

## Operating principle

Use the checklist as a completeness scaffold. Read all thresholds, rule applicability, time windows, currencies, platforms, KPI and SLA values from the current task inputs. Do not import values from other cases. Do not invent missing facts.

## Required execution order

1. Index the inputs: time window, platforms, raw records, noise rules, scoring rules, hard rules, currency, historical comparison, and action SLA rules.
2. Convert every missing decision input into a decision-gap ledger row before analysis. Record missing fact, decision impact, blocking status, required source, safe interim action, and prohibited inference.
3. Remove noise before scoring. Separate duplicates, water-army samples, stale samples, out-of-window samples, and boundary samples.
4. Compute totals before breakdowns. Reconcile every breakdown with the total.
5. Compute every required score and exposure component. Preserve unit, currency, denominator, and time window.
6. Apply hard rules only according to the applicability conditions in the current inputs.
7. Sort response queues only by explicit sorting keys. If no key is given, state the uncertainty.
8. Map actions to owner, time window, measurable KPI, and escalation trigger only when those facts exist in the inputs.
9. Run the completeness audit before final output.

## Required output blocks

- `input_lineage`: input file, sheet, rows, and measurement口径.
- `decision_gap_ledger`: missing fact, decision impact, blocking status, required source, safe interim action, and prohibited inference.
- `noise_removal_summary`: raw volume, exclusions, net volume, and effective negative volume.
- `score_table`: object or sub-event scores, initial level, correction, and final level.
- `platform_or_channel_breakdown`: platform or channel values.
- `total_exposure_breakdown`: total exposure and its components.
- `hard_rule_matrix`: each hard rule × each object, with applicable / not applicable / insufficient evidence.
- `ordering_rule`: sort keys, tie handling, and final queue.
- `action_kpi_matrix`: action, owner, time window, KPI, escalation trigger.
- `calculation_trace`: decisive formulas and复算 path.
- `boundary_notes`: missing inputs, conflicts, and facts that must not be fabricated.

## Completeness audit

Before finalizing, check:

1. Every decisive number appears explicitly.
2. Every total reconciles with its components.
3. Every percentage names its denominator.
4. Every currency amount names its currency and unit.
5. Every level has initial value, correction, and final value.
6. Every hard rule cites its applicability condition.
7. Every rule conflict is reported rather than silently resolved.
8. Every missing KPI, contact, date, threshold, or SLA appears in the decision-gap ledger with blocking status and prohibited inference.
9. No example value from another task is reused.
10. Explanatory text is removed before decisive numbers are removed.
