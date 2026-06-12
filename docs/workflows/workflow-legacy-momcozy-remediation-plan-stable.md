---
title: 旧 Momcozy 债务清偿预案
doc_type: workflow
module: skills-governance
topic: legacy-momcozy-remediation-plan
status: stable
created: 2026-06-11
updated: 2026-06-12
owner: self
source: human+ai
---

# 旧 Momcozy 债务清偿预案

## 0. 执行后状态

本文件是执行前预案的历史快照。Path B / Path C 已在 `20260612T021155Z_legacy-momcozy-remediation` 执行完成；当前结果以 `docs/workflows/workflow-legacy-momcozy-execution-result-stable.md` 为准。

## 1. 证据边界

本预案由 `layout/scripts/plan_legacy_momcozy_remediation.py` 读取本地仓库生成。

证据等级：`L2-fixture-or-dry-run`。

变更模式：`plan-only`。本预案只生成清单，不批量补 frontmatter，不移动文件，不删除旧证据。

## 2. 汇总指标

- Legacy skills: 69
- Legacy markdown files: 414
- Legacy JSON files: 69
- Path B frontmatter additions: 414
- Path C archive file mappings: 483
- Confirmation required before mutation: True

## 3. 机器可读数据资产

完整 Path B / Path C 清单应写入 `docs/workflows/workflow-legacy-momcozy-remediation-plan-data-stable.json`。

- Plan integrity status: pass
- Frontmatter paths: 414
- Unique frontmatter paths: 414
- Archive source paths: 483
- Unique archive source paths: 483
- Archive target paths: 483
- Unique archive target paths: 483

## 4. Path B：最小 Frontmatter 补齐预案

目标：保持 69 个旧 `tests/momcozy` 目录原位不变，只为旧 Markdown 补最小 YAML frontmatter。

默认元信息策略：`status=deprecated`，`doc_type=other`，`source=human+ai`，`created/updated=2026-06-11`。

样例清单：

- `skills/bm-brand-voice-extractor/tests/momcozy/README.md` -> status `deprecated`, topic `legacy-momcozy-readme`
- `skills/bm-brand-voice-extractor/tests/momcozy/acceptance-checklist.md` -> status `deprecated`, topic `legacy-momcozy-acceptance-checklist`
- `skills/bm-brand-voice-extractor/tests/momcozy/phase-a-summary.md` -> status `deprecated`, topic `legacy-momcozy-phase-a-summary`
- `skills/bm-brand-voice-extractor/tests/momcozy/phase-a-warnings-triage.md` -> status `deprecated`, topic `legacy-momcozy-warnings-triage`
- `skills/bm-brand-voice-extractor/tests/momcozy/scenario-input.md` -> status `deprecated`, topic `legacy-momcozy-scenario-input`
- `skills/bm-brand-voice-extractor/tests/momcozy/scenario-output.md` -> status `deprecated`, topic `legacy-momcozy-scenario-output`
- `skills/bm-marketing-content-suite/tests/momcozy/README.md` -> status `deprecated`, topic `legacy-momcozy-readme`
- `skills/bm-marketing-content-suite/tests/momcozy/acceptance-checklist.md` -> status `deprecated`, topic `legacy-momcozy-acceptance-checklist`
- `skills/bm-marketing-content-suite/tests/momcozy/phase-a-summary.md` -> status `deprecated`, topic `legacy-momcozy-phase-a-summary`
- `skills/bm-marketing-content-suite/tests/momcozy/phase-a-warnings-triage.md` -> status `deprecated`, topic `legacy-momcozy-warnings-triage`
- `skills/bm-marketing-content-suite/tests/momcozy/scenario-input.md` -> status `deprecated`, topic `legacy-momcozy-scenario-input`
- `skills/bm-marketing-content-suite/tests/momcozy/scenario-output.md` -> status `deprecated`, topic `legacy-momcozy-scenario-output`

执行前门禁：必须先备份 414 个 Markdown 文件，并再次运行文档债务审计确认 `blocking_issue_count=0`。

## 5. Path C：归档迁移映射预案

目标：将旧证据迁入 `archive/experiments/legacy-momcozy/{skill}/`，并在确认后保留迁移映射。

样例映射：

- `skills/bm-brand-voice-extractor/tests/momcozy/README.md` -> `archive/experiments/legacy-momcozy/bm-brand-voice-extractor/README.md`
- `skills/bm-brand-voice-extractor/tests/momcozy/acceptance-checklist.md` -> `archive/experiments/legacy-momcozy/bm-brand-voice-extractor/acceptance-checklist.md`
- `skills/bm-brand-voice-extractor/tests/momcozy/phase-a-summary.md` -> `archive/experiments/legacy-momcozy/bm-brand-voice-extractor/phase-a-summary.md`
- `skills/bm-brand-voice-extractor/tests/momcozy/phase-a-warnings-triage.md` -> `archive/experiments/legacy-momcozy/bm-brand-voice-extractor/phase-a-warnings-triage.md`
- `skills/bm-brand-voice-extractor/tests/momcozy/scenario-input.md` -> `archive/experiments/legacy-momcozy/bm-brand-voice-extractor/scenario-input.md`
- `skills/bm-brand-voice-extractor/tests/momcozy/scenario-output.md` -> `archive/experiments/legacy-momcozy/bm-brand-voice-extractor/scenario-output.md`
- `skills/bm-brand-voice-extractor/tests/momcozy/phase-a-validation.json` -> `archive/experiments/legacy-momcozy/bm-brand-voice-extractor/phase-a-validation.json`
- `skills/bm-marketing-content-suite/tests/momcozy/README.md` -> `archive/experiments/legacy-momcozy/bm-marketing-content-suite/README.md`
- `skills/bm-marketing-content-suite/tests/momcozy/acceptance-checklist.md` -> `archive/experiments/legacy-momcozy/bm-marketing-content-suite/acceptance-checklist.md`
- `skills/bm-marketing-content-suite/tests/momcozy/phase-a-summary.md` -> `archive/experiments/legacy-momcozy/bm-marketing-content-suite/phase-a-summary.md`
- `skills/bm-marketing-content-suite/tests/momcozy/phase-a-warnings-triage.md` -> `archive/experiments/legacy-momcozy/bm-marketing-content-suite/phase-a-warnings-triage.md`
- `skills/bm-marketing-content-suite/tests/momcozy/scenario-input.md` -> `archive/experiments/legacy-momcozy/bm-marketing-content-suite/scenario-input.md`

执行前门禁：必须先生成完整 JSON 映射，确认所有目标路径不冲突，并单独确认批量迁移。

## 6. Skill 级汇总

| Skill | MD | JSON | Frontmatter Additions | Archive Files | Archive Target Dir |
|---|---:|---:|---:|---:|---|
| `bm-brand-voice-extractor` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/bm-brand-voice-extractor` |
| `bm-marketing-content-suite` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/bm-marketing-content-suite` |
| `bm-viral-video-analyzer` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/bm-viral-video-analyzer` |
| `cbec-ai-product-designer` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/cbec-ai-product-designer` |
| `cbec-amazon-listing-expert` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/cbec-amazon-listing-expert` |
| `cbec-bestseller-pattern-analyzer` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/cbec-bestseller-pattern-analyzer` |
| `cbec-category-sourcing-report` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/cbec-category-sourcing-report` |
| `cbec-customer-voice-analyzer` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/cbec-customer-voice-analyzer` |
| `cbec-etsy-seo-optimizer` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/cbec-etsy-seo-optimizer` |
| `cbec-logo-designer` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/cbec-logo-designer` |
| `cbec-market-insight-selector` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/cbec-market-insight-selector` |
| `cbec-market-viability-auditor` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/cbec-market-viability-auditor` |
| `cbec-product-attribute-analyzer` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/cbec-product-attribute-analyzer` |
| `cbec-product-data-analyzer` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/cbec-product-data-analyzer` |
| `cbec-scenario-product-scout` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/cbec-scenario-product-scout` |
| `cbec-tech-pack-generator` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/cbec-tech-pack-generator` |
| `cbec-trend-timing-analyzer` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/cbec-trend-timing-analyzer` |
| `da-amazon-sorftime-research` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/da-amazon-sorftime-research` |
| `da-ecom-insights` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/da-ecom-insights` |
| `da-social-sentiment-tracker` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/da-social-sentiment-tracker` |
| `da-voc-sentiment-analyzer` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/da-voc-sentiment-analyzer` |
| `ecom-csv-processor` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/ecom-csv-processor` |
| `ecom-daily-report` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/ecom-daily-report` |
| `ecom-main-hub` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/ecom-main-hub` |
| `ecom-monthly-review` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/ecom-monthly-review` |
| `ecom-platform-price-monitor` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/ecom-platform-price-monitor` |
| `ecom-promo-analysis` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/ecom-promo-analysis` |
| `ecom-quarterly-strategy` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/ecom-quarterly-strategy` |
| `file-history-manager` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/file-history-manager` |
| `gtm-gtm-strategy-planner` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/gtm-gtm-strategy-planner` |
| `gtm-icp-profiler` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/gtm-icp-profiler` |
| `gtm-outreach-automation` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/gtm-outreach-automation` |
| `kee-anchor-based-text-splitter` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/kee-anchor-based-text-splitter` |
| `kee-knowledge-similarity-analyzer` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/kee-knowledge-similarity-analyzer` |
| `kee-mece-knowledge-extractor` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/kee-mece-knowledge-extractor` |
| `kee-semantic-bucketer` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/kee-semantic-bucketer` |
| `kee-semantic-density-analyzer` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/kee-semantic-density-analyzer` |
| `kee-semantic-document-chunker` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/kee-semantic-document-chunker` |
| `kee-taxonomy-normalizer` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/kee-taxonomy-normalizer` |
| `mkt-ad-creative` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/mkt-ad-creative` |
| `mkt-cold-email` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/mkt-cold-email` |
| `mkt-competitor-alternatives` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/mkt-competitor-alternatives` |
| `mkt-copywriting` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/mkt-copywriting` |
| `mkt-cro-optimization` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/mkt-cro-optimization` |
| `mkt-email-sequence` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/mkt-email-sequence` |
| `mkt-launch-strategy` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/mkt-launch-strategy` |
| `mkt-main-hub` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/mkt-main-hub` |
| `mkt-paid-ads` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/mkt-paid-ads` |
| `mkt-social-content` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/mkt-social-content` |
| `pp-competitor-intelligence` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/pp-competitor-intelligence` |
| `pp-jtbd-analyzer` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/pp-jtbd-analyzer` |
| `pp-product-research-matrix` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/pp-product-research-matrix` |
| `scm-inventory-forecaster` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/scm-inventory-forecaster` |
| `scm-logistics-optimizer` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/scm-logistics-optimizer` |
| `scm-logistics-tracker` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/scm-logistics-tracker` |
| `scm-main-hub` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/scm-main-hub` |
| `scm-supplier-evaluator` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/scm-supplier-evaluator` |
| `seo-competitor-analyzer` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/seo-competitor-analyzer` |
| `seo-content-optimizer` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/seo-content-optimizer` |
| `seo-geo-optimizer` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/seo-geo-optimizer` |
| `seo-main-hub` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/seo-main-hub` |
| `seo-multilingual` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/seo-multilingual` |
| `seo-technical-audit` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/seo-technical-audit` |
| `so-amazon-competitor-monitor` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/so-amazon-competitor-monitor` |
| `so-amazon-listing-optimizer` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/so-amazon-listing-optimizer` |
| `so-amazon-ppc-analyzer` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/so-amazon-ppc-analyzer` |
| `so-ecommerce-price-monitor` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/so-ecommerce-price-monitor` |
| `so-multi-platform-listing-generator` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/so-multi-platform-listing-generator` |
| `voc-single-post-intelligence-mining` | 6 | 1 | 6 | 7 | `archive/experiments/legacy-momcozy/voc-single-post-intelligence-mining` |

## 7. 结论

历史结论：本预案生成时推荐先保持 Path A，并要求 Path B / Path C 获得单独确认后执行。后续用户已授权 Path B / Path C，执行结果见 `docs/workflows/workflow-legacy-momcozy-execution-result-stable.md`。
