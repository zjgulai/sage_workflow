---
title: cbec-intelligence-radar Success Case - Claude Skills Weekly Signal Brief
doc_type: knowledge
module: cbec-intelligence-radar
topic: claude-skills-weekly-signal-brief
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# Success Case: Claude Skills Weekly Signal Brief

## Scenario

The user provides four simulated source cards and asks for a cross-border Claude Skills weekly brief with role classification, confidence labels, risks, and next watchlist items.

## Success Criteria

The skill succeeds when it ranks signals, classifies them by ecommerce role, preserves confidence labels, and blocks unsupported `latest` or `verified impact` claims.

## Verified Output Pattern

The passing output ranks listing-objection generation first, treats VOC miner comparison as medium-confidence, and keeps the claimed `30%` stockout reduction as an unverified lead.

## Evidence Boundary

This is `L2-fixture-or-dry-run` evidence. It proves the brief structure and source discipline on a controlled fixture, not live market truth.
