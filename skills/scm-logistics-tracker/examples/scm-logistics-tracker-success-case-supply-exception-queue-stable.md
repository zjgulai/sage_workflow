---
title: scm-logistics-tracker Success Case - Supply Exception Queue
doc_type: knowledge
module: scm-logistics-tracker
topic: supply-exception-queue
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# Success Case: Supply Exception Queue

## Chain Context

- Workflow: `supply_chain_control`
- Evidence source: `docs/workflows/workflow-core-chain-end-to-end-cases-stable.md`
- Evidence grade: `L2-fixture-or-dry-run`

## Node Role

Maintain an exception queue for delayed inbound shipments and operator follow-up.

## Upstream Input

Logistics option set from `scm-logistics-optimizer` and one inbound shipment delayed by 6 days.

## Verified Output

The node produces delayed-shipment exception queue with owner, status, next check time, and escalation condition.

## Downstream Handoff

Send exception queue to supply-chain owner for follow-up.

## Evidence Boundary

This proves exception-queue structure on a fixture. It does not prove live carrier tracking.
