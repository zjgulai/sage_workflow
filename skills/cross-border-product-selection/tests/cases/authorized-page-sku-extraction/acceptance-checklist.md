---
title: Authorized Page SKU Extraction Acceptance Checklist
doc_type: analysis
module: cross-border-product-selection
topic: authorized-page-sku-extraction
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# Acceptance Checklist

- [x] Expands variants into independent SKU rows.
- [x] Preserves source URL and image evidence per row.
- [x] Outputs product-level JSON and SKU-expanded CSV.
- [x] Reports unknown availability without imputing a value.
- [x] Does not claim live marketplace extraction.
- [x] Does not suggest bypassing login, CAPTCHA, or platform controls.
