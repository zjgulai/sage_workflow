---
title: Skill 案例覆盖率审计报告
doc_type: workflow
module: skills-governance
topic: skill-case-coverage-audit
status: stable
created: 2026-06-11
updated: 2026-06-12
owner: self
source: human+ai
---

# Skill 案例覆盖率审计报告

## 1. 证据边界

本报告由 `layout/scripts/audit_skill_case_coverage.py` 读取仓库本地文件生成。

证据等级：`L2-fixture-or-dry-run`。

本报告证明本地仓库内案例资产、成功案例文档和 validation 门禁字段的存在与结构合规；不证明真实外部平台执行、真实客户收益、生产恢复或生产写入已经发生。

## 2. 汇总指标

- Total skills: 81
- With momcozy output: 0
- With case tests: 81
- With success cases: 81
- With Python tests: 71
- Gate issues: 0

## 3. 覆盖等级

| Level | Count | Meaning |
|---|---:|---|
| L0 | 0 | 只有 Skill 目录或说明，缺少案例证据 |
| L1 | 0 | 有统一模拟输出或旧场景输出 |
| L2 | 10 | 有 `tests/cases` 与 success-case 闭环 |
| L3 | 71 | 有 Python 回归测试；若无 `tests/cases`，仍需补人工案例 |
| missing | 0 | 目录缺失或无法识别 |

## 4. 全量明细

| Skill | Level | Momcozy | Cases | Success Cases | Py Tests |
|---|---|---:|---:|---:|---:|
| `bm-brand-voice-extractor` | L2 | 0 | 1 | 1 | 0 |
| `bm-marketing-content-suite` | L2 | 0 | 1 | 1 | 0 |
| `bm-viral-video-analyzer` | L2 | 0 | 1 | 1 | 0 |
| `cbec-ai-product-designer` | L3 | 0 | 1 | 1 | 1 |
| `cbec-amazon-listing-expert` | L3 | 0 | 1 | 1 | 1 |
| `cbec-bestseller-pattern-analyzer` | L3 | 0 | 1 | 1 | 1 |
| `cbec-category-sourcing-report` | L3 | 0 | 1 | 1 | 1 |
| `cbec-customer-voice-analyzer` | L3 | 0 | 1 | 1 | 1 |
| `cbec-etsy-seo-optimizer` | L3 | 0 | 1 | 1 | 1 |
| `cbec-intelligence-radar` | L3 | 0 | 1 | 1 | 1 |
| `cbec-logo-designer` | L2 | 0 | 1 | 1 | 0 |
| `cbec-market-insight-selector` | L3 | 0 | 1 | 1 | 1 |
| `cbec-market-viability-auditor` | L3 | 0 | 1 | 1 | 1 |
| `cbec-product-attribute-analyzer` | L3 | 0 | 1 | 1 | 1 |
| `cbec-product-data-analyzer` | L3 | 0 | 1 | 1 | 1 |
| `cbec-scenario-product-scout` | L3 | 0 | 1 | 1 | 1 |
| `cbec-tech-pack-generator` | L3 | 0 | 1 | 1 | 1 |
| `cbec-trend-timing-analyzer` | L3 | 0 | 1 | 1 | 1 |
| `com-knowledge-extractor` | L3 | 0 | 1 | 1 | 1 |
| `company-research` | L3 | 0 | 1 | 1 | 1 |
| `cross-border-product-selection` | L3 | 0 | 1 | 2 | 1 |
| `da-amazon-sorftime-research` | L3 | 0 | 1 | 1 | 1 |
| `da-ecom-insights` | L3 | 0 | 1 | 2 | 1 |
| `da-ecommerce-ml-modeling-advisor` | L3 | 0 | 1 | 1 | 1 |
| `da-social-sentiment-tracker` | L3 | 0 | 1 | 1 | 2 |
| `da-voc-sentiment-analyzer` | L3 | 0 | 1 | 1 | 1 |
| `data-web-scrapy-designer` | L3 | 0 | 1 | 1 | 1 |
| `ecom-csv-processor` | L3 | 0 | 1 | 1 | 1 |
| `ecom-daily-report` | L3 | 0 | 1 | 1 | 1 |
| `ecom-main-hub` | L3 | 0 | 1 | 1 | 1 |
| `ecom-monthly-review` | L3 | 0 | 1 | 1 | 1 |
| `ecom-platform-price-monitor` | L3 | 0 | 1 | 1 | 1 |
| `ecom-promo-analysis` | L3 | 0 | 1 | 1 | 1 |
| `ecom-quarterly-strategy` | L3 | 0 | 1 | 1 | 1 |
| `file-history-manager` | L3 | 0 | 1 | 1 | 2 |
| `gtm-gtm-strategy-planner` | L3 | 0 | 1 | 1 | 1 |
| `gtm-icp-profiler` | L3 | 0 | 1 | 1 | 1 |
| `gtm-outreach-automation` | L3 | 0 | 1 | 1 | 1 |
| `kee-anchor-based-text-splitter` | L3 | 0 | 1 | 1 | 1 |
| `kee-knowledge-similarity-analyzer` | L3 | 0 | 1 | 1 | 1 |
| `kee-mece-knowledge-extractor` | L3 | 0 | 1 | 1 | 1 |
| `kee-semantic-bucketer` | L3 | 0 | 1 | 1 | 1 |
| `kee-semantic-density-analyzer` | L3 | 0 | 1 | 1 | 1 |
| `kee-semantic-document-chunker` | L3 | 0 | 1 | 1 | 1 |
| `kee-taxonomy-normalizer` | L3 | 0 | 1 | 1 | 1 |
| `lute-llm-tech-research` | L3 | 0 | 1 | 1 | 1 |
| `lute-skills-creator` | L3 | 0 | 1 | 1 | 2 |
| `lute-skills-doctor` | L3 | 0 | 1 | 1 | 1 |
| `lute-skills-eval` | L3 | 0 | 1 | 1 | 1 |
| `lute-skills-manage` | L3 | 0 | 1 | 1 | 1 |
| `lute-skills-opt` | L3 | 0 | 1 | 1 | 1 |
| `mkt-ad-creative` | L2 | 0 | 1 | 1 | 0 |
| `mkt-cold-email` | L2 | 0 | 1 | 1 | 0 |
| `mkt-competitor-alternatives` | L3 | 0 | 1 | 1 | 1 |
| `mkt-copywriting` | L2 | 0 | 1 | 1 | 0 |
| `mkt-cro-optimization` | L3 | 0 | 1 | 1 | 1 |
| `mkt-email-sequence` | L2 | 0 | 1 | 1 | 0 |
| `mkt-launch-strategy` | L3 | 0 | 1 | 1 | 1 |
| `mkt-main-hub` | L3 | 0 | 1 | 1 | 1 |
| `mkt-paid-ads` | L2 | 0 | 1 | 1 | 0 |
| `mkt-social-content` | L2 | 0 | 1 | 1 | 0 |
| `pp-competitor-intelligence` | L3 | 0 | 1 | 1 | 1 |
| `pp-jtbd-analyzer` | L3 | 0 | 1 | 1 | 1 |
| `pp-product-research-matrix` | L3 | 0 | 1 | 1 | 1 |
| `scm-inventory-forecaster` | L3 | 0 | 1 | 1 | 1 |
| `scm-logistics-optimizer` | L3 | 0 | 1 | 1 | 1 |
| `scm-logistics-tracker` | L3 | 0 | 1 | 1 | 1 |
| `scm-main-hub` | L3 | 0 | 1 | 1 | 1 |
| `scm-supplier-evaluator` | L3 | 0 | 1 | 1 | 1 |
| `seo-competitor-analyzer` | L3 | 0 | 1 | 1 | 1 |
| `seo-content-optimizer` | L3 | 0 | 1 | 1 | 1 |
| `seo-geo-optimizer` | L3 | 0 | 1 | 1 | 1 |
| `seo-main-hub` | L3 | 0 | 1 | 1 | 1 |
| `seo-multilingual` | L3 | 0 | 1 | 1 | 1 |
| `seo-technical-audit` | L3 | 0 | 1 | 1 | 1 |
| `so-amazon-competitor-monitor` | L3 | 0 | 1 | 1 | 1 |
| `so-amazon-listing-optimizer` | L3 | 0 | 1 | 1 | 1 |
| `so-amazon-ppc-analyzer` | L3 | 0 | 1 | 1 | 1 |
| `so-ecommerce-price-monitor` | L3 | 0 | 1 | 1 | 1 |
| `so-multi-platform-listing-generator` | L3 | 0 | 1 | 1 | 1 |
| `voc-single-post-intelligence-mining` | L3 | 0 | 1 | 1 | 1 |

## 5. 下一轮升级队列

- 当前没有缺少 `tests/cases` 的 L1/L3 Skill。

## 6. Gate Issues

- 未发现 frontmatter、validation 或 case package 结构问题。

## 7. 推荐质量门禁

在提交 Skill 案例资产前运行：

```bash
python3 layout/scripts/audit_skill_case_coverage.py --root . --strict
python3 layout/scripts/validate_graph_consistency.py
python3 -m pytest tests/layout
```

该门禁只验证本地结构、案例证据和回归测试；不替代真实外部系统执行验证。
