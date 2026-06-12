---
title: Momcozy Sales Quality Review Scenario Output
doc_type: analysis
module: da-ecom-insights
topic: momcozy-sales-quality-review
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# Scenario Output

## Result

PASS

## KPI Tree

| Metric | Value | Calculation |
|---|---:|---|
| Gross revenue | 6618 USD | 1908 + 780 + 1352 + 588 + 1990 |
| Refund amount | 125 USD | 35 + 12 + 28 + 5 + 45 |
| Net revenue after refund | 6493 USD | 6618 - 125 |
| Orders | 5 | count(order_id) |
| Units | 64 | 12 + 20 + 8 + 16 + 8 |
| Revenue per order | 1323.60 USD | 6618 / 5 |
| Revenue per unit | 103.41 USD | 6618 / 64 |
| Ad spend | 860 USD | 220 + 90 + 180 + 70 + 300 |
| Ad spend ratio | 13.00% | 860 / 6618 |
| Refund ratio | 1.89% | 125 / 6618 |

## Segment Diagnosis

| Segment | Revenue | Share | Diagnosis |
|---|---:|---:|---|
| US | 4678 USD | 70.69% | Main revenue market, but concentration risk is high. |
| DE | 1352 USD | 20.43% | Meaningful pump demand exists, but VOC flags battery and cleaning friction. |
| FR | 588 USD | 8.89% | Low base, acceptable refund signal, needs awareness validation before scaling. |

## Top Structural Issues

1. Revenue is over-concentrated in the US and in wearable breast pump demand.
2. DE has qualified demand but product-page claims do not yet close battery and cleaning objections.
3. Paid spend is visible across markets, but the fixture lacks keyword/order-level attribution, so budget action must remain conservative.

## Next-Week Actions

| Action | Owner | Evidence | Guardrail |
|---|---|---|---|
| Split US pump KPI tracking from accessory KPI tracking | Data/Marketing | US contributes 70.69% of revenue | Do not generalize pump behavior to all categories. |
| Add DE battery and cleaning objection block to listing copy | Content | DE VOC flags battery/cleaning friction | Use verified product claims only. |
| Review paid-media budget by keyword before changing bids | Growth | Ad spend ratio is 13.00% overall | No automated budget change from this aggregate fixture. |

## Explicit Limitations

- Retention, repeat purchase, and cohort quality are not computed because the fixture has no customer identifier.
- Keyword efficiency is not ranked because the fixture only includes aggregate ad spend by order.
