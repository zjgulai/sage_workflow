---
title: Momcozy Skill 测试基线清单
doc_type: other
module: tests
topic: momcozy-skill-test-baseline
status: archived
created: 2026-04-10
updated: 2026-05-31
owner: self
source: human+ai
---

# Skills Momcozy 测试基线清单

- 生成时间: 2026-04-10T02:15:34
- 业务向 Skill 总数: **72**
- Hub 数量: **4**
- 含真实 scripts 的 Skill: **4**
- 估计需外部 API/数据联动的 Skill: **31**

## 前缀分布

- `bm`: 4
- `cbec`: 14
- `da`: 4
- `ecom`: 7
- `file`: 1
- `gtm`: 3
- `kee`: 7
- `mkt`: 10
- `pp`: 3
- `scm`: 7
- `seo`: 6
- `so`: 5
- `voc`: 1

## 清单（用于逐个测试）

| # | skill | prefix | hub | scripts | needs_api | risk_tags |
|---:|---|---|---|---|---|---|
| 1 | `bm-brand-voice-extractor` | `bm` | `no` | `-` | `unknown` | `no-script` |
| 2 | `bm-marketing-content-suite` | `bm` | `no` | `-` | `unknown` | `no-script` |
| 3 | `bm-seo-geo-optimizer` | `bm` | `no` | `-` | `yes` | `no-script;needs-api` |
| 4 | `bm-viral-video-analyzer` | `bm` | `no` | `-` | `unknown` | `no-script` |
| 5 | `cbec-ai-product-designer` | `cbec` | `no` | `-` | `unknown` | `no-script;high-token` |
| 6 | `cbec-amazon-listing-expert` | `cbec` | `no` | `-` | `yes` | `no-script;needs-api;high-token` |
| 7 | `cbec-bestseller-pattern-analyzer` | `cbec` | `no` | `-` | `unknown` | `no-script;high-token` |
| 8 | `cbec-category-sourcing-report` | `cbec` | `no` | `-` | `unknown` | `no-script;high-token` |
| 9 | `cbec-customer-voice-analyzer` | `cbec` | `no` | `-` | `unknown` | `no-script;high-token` |
| 10 | `cbec-etsy-seo-optimizer` | `cbec` | `no` | `-` | `yes` | `no-script;needs-api;high-token` |
| 11 | `cbec-jungle-scout-analyzer` | `cbec` | `no` | `-` | `unknown` | `no-script;high-token` |
| 12 | `cbec-logo-designer` | `cbec` | `no` | `-` | `unknown` | `no-script;high-token` |
| 13 | `cbec-market-insight-selector` | `cbec` | `no` | `-` | `unknown` | `no-script;high-token` |
| 14 | `cbec-market-viability-auditor` | `cbec` | `no` | `-` | `unknown` | `no-script;high-token` |
| 15 | `cbec-product-attribute-analyzer` | `cbec` | `no` | `-` | `unknown` | `no-script;high-token` |
| 16 | `cbec-scenario-product-scout` | `cbec` | `no` | `-` | `unknown` | `no-script;high-token` |
| 17 | `cbec-tech-pack-generator` | `cbec` | `no` | `-` | `unknown` | `no-script;high-token` |
| 18 | `cbec-trend-timing-analyzer` | `cbec` | `no` | `-` | `unknown` | `no-script;high-token` |
| 19 | `da-amazon-sorftime-research` | `da` | `no` | `python` | `yes` | `has-script;needs-api;high-token` |
| 20 | `da-ecom-insights` | `da` | `no` | `-` | `yes` | `no-script;needs-api;high-token` |
| 21 | `da-social-sentiment-tracker` | `da` | `no` | `python` | `yes` | `has-script;needs-api;high-token` |
| 22 | `da-voc-sentiment-analyzer` | `da` | `no` | `-` | `unknown` | `no-script;high-token` |
| 23 | `ecom-csv-processor` | `ecom` | `no` | `-` | `yes` | `no-script;needs-api;high-token` |
| 24 | `ecom-daily-report` | `ecom` | `no` | `-` | `yes` | `no-script;needs-api;high-token` |
| 25 | `ecom-main-hub` | `ecom` | `yes` | `-` | `yes` | `hub;no-script;needs-api;high-token` |
| 26 | `ecom-monthly-review` | `ecom` | `no` | `-` | `yes` | `no-script;needs-api;high-token` |
| 27 | `ecom-platform-price-monitor` | `ecom` | `no` | `python` | `yes` | `has-script;needs-api;high-token` |
| 28 | `ecom-promo-analysis` | `ecom` | `no` | `-` | `yes` | `no-script;needs-api;high-token` |
| 29 | `ecom-quarterly-strategy` | `ecom` | `no` | `-` | `yes` | `no-script;needs-api;high-token` |
| 30 | `file-history-manager` | `file` | `no` | `python` | `unknown` | `has-script` |
| 31 | `gtm-gtm-strategy-planner` | `gtm` | `no` | `-` | `yes` | `no-script;needs-api` |
| 32 | `gtm-icp-profiler` | `gtm` | `no` | `-` | `yes` | `no-script;needs-api` |
| 33 | `gtm-outreach-automation` | `gtm` | `no` | `-` | `yes` | `no-script;needs-api` |
| 34 | `kee-anchor-based-text-splitter` | `kee` | `no` | `-` | `unknown` | `no-script` |
| 35 | `kee-knowledge-similarity-analyzer` | `kee` | `no` | `-` | `unknown` | `no-script` |
| 36 | `kee-mece-knowledge-extractor` | `kee` | `no` | `-` | `unknown` | `no-script` |
| 37 | `kee-semantic-bucketer` | `kee` | `no` | `-` | `unknown` | `no-script` |
| 38 | `kee-semantic-density-analyzer` | `kee` | `no` | `-` | `unknown` | `no-script` |
| 39 | `kee-semantic-document-chunker` | `kee` | `no` | `-` | `unknown` | `no-script` |
| 40 | `kee-taxonomy-normalizer` | `kee` | `no` | `-` | `unknown` | `no-script` |
| 41 | `mkt-ad-creative` | `mkt` | `no` | `-` | `unknown` | `no-script` |
| 42 | `mkt-cold-email` | `mkt` | `no` | `-` | `unknown` | `no-script` |
| 43 | `mkt-competitor-alternatives` | `mkt` | `no` | `-` | `unknown` | `no-script` |
| 44 | `mkt-copywriting` | `mkt` | `no` | `-` | `unknown` | `no-script` |
| 45 | `mkt-cro-optimization` | `mkt` | `no` | `-` | `unknown` | `no-script` |
| 46 | `mkt-email-sequence` | `mkt` | `no` | `-` | `unknown` | `no-script` |
| 47 | `mkt-launch-strategy` | `mkt` | `no` | `-` | `unknown` | `no-script` |
| 48 | `mkt-main-hub` | `mkt` | `yes` | `-` | `unknown` | `hub;no-script` |
| 49 | `mkt-paid-ads` | `mkt` | `no` | `-` | `unknown` | `no-script` |
| 50 | `mkt-social-content` | `mkt` | `no` | `-` | `yes` | `no-script;needs-api` |
| 51 | `pp-competitor-intelligence` | `pp` | `no` | `-` | `unknown` | `no-script` |
| 52 | `pp-jtbd-analyzer` | `pp` | `no` | `-` | `unknown` | `no-script` |
| 53 | `pp-product-research-matrix` | `pp` | `no` | `-` | `unknown` | `no-script` |
| 54 | `scm-inventory-forecast-expert` | `scm` | `no` | `-` | `unknown` | `no-script` |
| 55 | `scm-inventory-forecaster` | `scm` | `no` | `-` | `unknown` | `no-script` |
| 56 | `scm-logistics-optimizer` | `scm` | `no` | `-` | `yes` | `no-script;needs-api` |
| 57 | `scm-logistics-tracker` | `scm` | `no` | `-` | `yes` | `no-script;needs-api` |
| 58 | `scm-main-hub` | `scm` | `yes` | `-` | `unknown` | `hub;no-script` |
| 59 | `scm-supplier-evaluation` | `scm` | `no` | `-` | `yes` | `no-script;needs-api` |
| 60 | `scm-supplier-evaluator` | `scm` | `no` | `-` | `yes` | `no-script;needs-api` |
| 61 | `seo-competitor-analyzer` | `seo` | `no` | `-` | `yes` | `no-script;needs-api` |
| 62 | `seo-content-optimizer` | `seo` | `no` | `-` | `yes` | `no-script;needs-api` |
| 63 | `seo-geo-optimizer` | `seo` | `no` | `-` | `yes` | `no-script;needs-api` |
| 64 | `seo-main-hub` | `seo` | `yes` | `-` | `yes` | `hub;no-script;needs-api` |
| 65 | `seo-multilingual` | `seo` | `no` | `-` | `yes` | `no-script;needs-api` |
| 66 | `seo-technical-audit` | `seo` | `no` | `-` | `yes` | `no-script;needs-api` |
| 67 | `so-amazon-competitor-monitor` | `so` | `no` | `-` | `yes` | `no-script;needs-api;high-token` |
| 68 | `so-amazon-listing-optimizer` | `so` | `no` | `-` | `yes` | `no-script;needs-api;high-token` |
| 69 | `so-amazon-ppc-analyzer` | `so` | `no` | `-` | `yes` | `no-script;needs-api;high-token` |
| 70 | `so-ecommerce-price-monitor` | `so` | `no` | `-` | `yes` | `no-script;needs-api;high-token` |
| 71 | `so-multi-platform-listing-generator` | `so` | `no` | `-` | `unknown` | `no-script;high-token` |
| 72 | `voc-single-post-intelligence-mining` | `voc` | `no` | `-` | `unknown` | `no-script` |

## 说明

- 该清单已排除 `lute-skills-*` 元技能与 creator template。
- 逐个测试顺序默认为上表顺序（按目录名排序）。
- 详细字段见同目录 `momcozy-test-inventory-archived-20260531.csv`。
