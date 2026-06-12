---
title: mkt-paid-ads Success Case - Momcozy PPC Budget Reallocation
doc_type: knowledge
module: mkt-paid-ads
topic: momcozy-ppc-budget-reallocation
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# Success Case: Momcozy PPC Budget Reallocation

## Scenario

A user provides simulated Amazon PPC data across US, DE, and FR campaigns and asks for budget reallocation, keyword actions, creative tests, and risk controls.

## Success Criteria

The skill succeeds when it:

- Calculates blended and campaign-level ACOS and CPA.
- Maps each campaign to a concrete action.
- Keeps recommendations within a one-week test window.
- Requires approval for budget, bid, and product-claim changes.

## Verified Output Pattern

The passing output identifies `hands free breast pump exact` as the cleanest scale candidate at `8.93%` ACOS, reduces `quiet wearable pump phrase` by `15%`, localizes the DE test, and holds FR expansion because CPA is `35.10 USD`.

## Reuse Note

Use this case as the baseline L2 evidence case for `mkt-paid-ads` before adding malformed attribution and inventory-constrained PPC cases.
