---
name: crisis-statement-approval-checklist
description: |
  Audit crisis communication approval packages for completeness, approval-chain fit, forbidden language, missing required fields, and commitment boundaries before submission or publication.
  Use when user mentions "危机口径审批", "消费者公告", "平台说明", "媒体回应", "内部FAQ", "禁用语", or asks whether crisis statements are ready for approval or release.
version: "0.1.1"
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
  network_access: none
---

# Crisis Statement Approval Checklist

Audit crisis communication approval packages before submission or publication.

## Operating principle

Use the checklist as a release gate. Read crisis level rules, approval chains, required fields, forbidden language, permitted remedies, channels, deadlines and languages from the current task inputs. Do not invent contacts, dates, approvers, KPI, legal facts or remediation commitments.

## Required execution order

1. Determine the crisis level from the current inputs.
2. Derive the approval chain from that level.
3. Inventory the required statement types and required fields. Convert every missing required fact into a decision-gap ledger row with decision impact, blocking status, required source, safe interim action, and prohibited inference.
4. Separate facts, commitments, uncertainties and prohibited claims.
5. Check forbidden language item by item.
6. Reconcile batch, inventory, complaint and public-opinion numbers.
7. Check publication channel, owner, deadline and language version.
8. Check remediation terms against explicit authorization.
9. Check follow-up actions and escalation triggers.
10. Decide approval readiness: ready, needs supplementation, or not ready.

## Required output blocks

- `crisis_level_and_chain`: level, evidence, and full approval chain.
- `four_statement_matrix`: consumer notice, platform statement, media response, and internal FAQ status.
- `decision_gap_ledger`: absent required facts as rows with fact, decision impact, blocking status, required source, safe interim action, and prohibited inference.
- `forbidden_language_check`: item-by-item result.
- `fact_commitment_boundary`: facts, commitments, uncertainties and prohibited claims.
- `batch_closure`: produced, sold, inventory, in-transit and channel distribution.
- `complaint_metrics`: ticket categories, counts, proportions and platform sentiment indicators.
- `publication_sla`: channel, owner, deadline and language version.
- `remediation_terms`: replacement, refund, compensation and non-promisable items.
- `followup_plan`: freeze, inspection, supplier accountability and public-opinion escalation triggers.
- `approval_readiness`: ready / needs supplementation / not ready.
- `boundary_notes`: missing evidence, conflicts and facts that must not be fabricated.

## Completeness audit

Before finalizing, check:

1. Level determination precedes statement drafting.
2. Approval chain is complete and consistent with the level.
3. Each of the four statement types is marked complete, missing, or not applicable.
4. Missing contact entry, effective date, approver, approval time and approval status are explicit decision-gap rows.
5. Forbidden language is checked item by item.
6. Facts, commitments and speculation are separated.
7. Remediation does not exceed explicit authorization.
8. Batch closure numbers reconcile.
9. Publication SLA includes owner and language.
10. Follow-up actions include triggers, not only action names.
11. Approval readiness is stated.
12. Marketing language is removed when it reduces verifiability.
