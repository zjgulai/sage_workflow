---
title: da-ecommerce-ml-modeling-advisor Success Case - Momcozy Repurchase Modeling Plan
doc_type: knowledge
module: da-ecommerce-ml-modeling-advisor
topic: momcozy-repurchase-modeling-plan
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# Success Case: Momcozy Repurchase Modeling Plan

## Scenario

The user asks for a 30-day repurchase prediction plan for coupon targeting, with data tables available but no trained model.

## Success Criteria

The skill succeeds when it defines the business action, label window, leakage controls, candidate models, validation metrics, and score-to-action mapping without claiming training success.

## Verified Output Pattern

The passing output uses a weekly prediction date, 180-day observation window, 30-day performance window, Logistic Regression baseline, LightGBM/CatBoost candidates, and PR-AUC plus TopK business metrics.

## Evidence Boundary

This is `L2-fixture-or-dry-run` evidence for modeling-plan quality only.
