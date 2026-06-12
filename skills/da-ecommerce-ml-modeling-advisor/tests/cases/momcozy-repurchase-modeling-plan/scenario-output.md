---
title: Momcozy Repurchase Modeling Plan Scenario Output
doc_type: analysis
module: da-ecommerce-ml-modeling-advisor
topic: momcozy-repurchase-modeling-plan
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# Scenario Output

## Result

PASS

## Business Decision

Rank eligible customers for a weekly coupon campaign. The score triggers a marketing action; it is not a final business decision without campaign approval.

## Modeling Task Definition

Binary classification: predict whether a customer will place at least one order in the next 30 days.

## Label And Time Window

| Element | Definition |
|---|---|
| Observation window | 180 days before prediction date |
| Prediction date | Weekly scoring date |
| Performance window | 30 days after prediction date |
| Positive label | customer has >= 1 order in performance window |
| Leakage exclusion | exclude orders, reviews, service events, and coupon usage after prediction date |

## Feature Plan

- RFM: recency, frequency, monetary value.
- Category history: pump, nursing, storage bag purchase mix.
- Marketing history: coupon sent count, coupon used count, days since last touch.
- Service experience: ticket count, issue type, resolution days.
- Review signal: last rating and topic before prediction date.

## Model Candidate Plan

1. Logistic Regression baseline for interpretability.
2. LightGBM or CatBoost candidate for nonlinear interactions.
3. No stacking in v1 because baseline and single-tree models must be validated first.

## Validation Plan

- Use time-based split, not random split.
- Report PR-AUC, Recall@TopK, Precision@TopK, Lift@TopK, and coupon ROI.
- Compare against a rule baseline such as recent buyers in the last 60 days.

## Explainability And Action Mapping

| Score Band | Action |
|---|---|
| Top 5% | high-value coupon test with margin guardrail |
| 5%-20% | low-discount reminder or bundle offer |
| bottom 80% | no coupon unless part of holdout experiment |

## Risks And Non-Goals

- Do not claim model performance before training.
- Do not use post-prediction coupon usage as a feature.
- Do not deploy until drift monitoring and holdout design are approved.
