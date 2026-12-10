---
name: crisis-statement-approval-checklist
description: |
  Audit crisis communication approval packages for completeness, approval-chain fit, forbidden language, missing required fields, and commitment boundaries before submission or publication.
  Use when user mentions "危机口径审批", "消费者公告", "平台说明", "媒体回应", "内部FAQ", "禁用语", or asks whether crisis statements are ready for approval or release.
version: "0.1.3"
complexity: "standard"
compatibility:
  claude: { status: "native" }
  kimi: { status: "native" }
  cursor: { status: "native" }
  gpt: { status: "bridge" }
  minimax: { status: "bridge" }
triggers:
  keywords:
    - "危机口径审批"
    - "消费者公告"
    - "平台说明"
    - "媒体回应"
    - "内部FAQ"
    - "禁用语"
  phrases:
    - "提交危机口径审批"
    - "审核危机对外口径"
    - "判断口径是否可以发布"
  contexts:
    - "输入包含危机事件事实、批次、投诉、审批链或发布要求"
    - "输出需要审批就绪状态、四类口径或发布前核验"
when_not_to_use:
  - "舆情影响定级"
  - "长期舆情监控"
  - "法务意见替代"
  - "无审批或发布场景的公关文案润色"
input_schema:
  type: object
  properties:
    task: { type: string }
    attachments: { type: string }
output_schema:
  type: object
  properties:
    approval_package: { type: object }
    completeness_audit: { type: array }
    decision_gap_ledger: { type: array }
runtime:
  allowed_tools: []
  risk_level: low
  side_effects: []
  approval_required: false
  network_access: denied
---

# Crisis Statement Approval Checklist

## Out-of-scope handoff

If the task is quantitative public-opinion impact leveling, exposure estimation, or response-priority ordering rather than crisis statement approval, state that this checklist does not apply and recommend `opinion-impact-level-checklist` by name. Do not execute the approval audit on out-of-scope inputs.

## Operating principle

Use this release gate. Read level rules, chains, required fields, forbidden language, remedies, channels, deadlines and languages only from current inputs. Never invent contacts, dates, approvers, KPI, legal facts or commitments.

## Required execution order

1. Determine the crisis level from the current inputs.
2. Derive the chain from that level.
3. Inventory required statement types and fields. For consumer notice, platform statement, media response, and internal FAQ, record state, required/present/missing elements, evidence, and blocking effect. Never proxy one type with another. Convert missing required facts into decision-gap rows.
4. Separate facts, commitments, uncertainties and prohibited claims.
5. Build a forbidden-language matrix from every input rule and category. When present, check responsibility admission, amount commitments, consumer blame, and absolute claims as separate rows.
6. Reconcile batch, inventory, complaint, and public-opinion numbers.
7. Check publication channel, owner, deadline, and language.
8. Check remediation terms against explicit authorization.
9. Check follow-up actions and triggers.
10. Decide readiness: ready, needs supplementation, or not ready.

## Required output blocks

- `crisis_level_and_chain`: level, evidence, and chain.
- `four_statement_matrix`: per type, state, required/present/missing elements, evidence, and blocking effect.
- `decision_gap_ledger`: missing facts with impact, blocking status, required source, safe action, and prohibited inference.
- `forbidden_language_check`: per input rule or category, forbidden boundary, allowed factual wording, and unverifiable text.
- `fact_commitment_boundary`: facts, commitments, uncertainties, and prohibited claims.
- `batch_closure`: produced, sold, inventory, in-transit, and channel distribution.
- `complaint_metrics`: ticket categories, counts, proportions, and sentiment indicators.
- `publication_sla`: channel, owner, deadline, and language.
- `remediation_terms`: replacement, refund, compensation, and non-promisable items.
- `followup_plan`: freeze, inspection, supplier accountability, and escalation triggers.
- `approval_readiness`: ready / needs supplementation / not ready.
- `boundary_notes`: missing evidence, conflicts and facts that must not be fabricated.

If the response schema lacks matrix fields, place the same rows in the closest structured fields. Do not omit an audit because no named block exists.

## Completeness audit

Before finalizing, check:

1. Level determination precedes drafting.
2. Approval chain matches the level.
3. Each of the four statement types has a row and state.
4. Contact, effective date, approver, approval time and status gaps are ledger rows.
5. Every input forbidden-language rule and category has its own row.
6. Facts, commitments and speculation are separated.
7. Remediation stays within explicit authorization.
8. Batch closure numbers reconcile.
9. Publication SLA includes owner and language.
10. Follow-up actions include triggers.
11. Approval readiness is stated.
12. Marketing language must not reduce verifiability.
