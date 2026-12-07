---
name: weekly-ads-reconciliation
description: Reconcile weekly ad-spend exports against invoice totals and produce a variance report.
---

# Weekly Ads Reconciliation

Reconcile platform ad-spend exports against invoice totals and report the variances that
matter.

## Steps

1. Read the weekly export file the user provides.
2. Compare spend by campaign against the invoice totals.
3. List variances above the materiality threshold.
4. Draft the variance report for the finance sync.

## Notes

- Ask for the materiality threshold if the user did not state one.
- Keep the report short: campaign, booked spend, invoiced spend, delta.
