---
title: Skill L3 质量增强 Batch 9-I
doc_type: workflow
module: skills-governance
topic: l3-quality-research-seo-data-batch9i
status: stable
created: 2026-06-12
updated: 2026-06-12
owner: self
source: human+ai
---

# Skill L3 质量增强 Batch 9-I

## 1. 证据边界

Batch 9-I 是后 L3 阶段的第九批质量增强。本批不提升覆盖等级，因为 81 个正式 Skill 已全部达到项目口径 L3；本批目标是降低 SEO、情报、技术规格、公司调研、Amazon 类目研究、ML 建模、社媒情绪、LLM 技术研究和内容优化案例中的研究证据契约债务。

证据等级仍为 `L2-fixture-or-dry-run` 加本地 Python 回归测试。

本批次证明：

- 10 个 SEO、调研、数据洞察和技术研究案例目录均新增 `golden-fixture.json`。
- golden fixture 固定 required output fields、contract rules、failure modes、forbidden claims 和 evidence boundary。
- 对应 Python 回归测试会解析 golden fixture，校验 skill/case/evidence 绑定、关键字段、证据来源、禁止声明和边界标注。
- `da-amazon-sorftime-research` 与 `da-social-sentiment-tracker` 新增案例回归测试，使其业务案例不再只依赖脚本级测试。

本批次不证明：

- 真实 Etsy 排名、真实 SERP、真实 SEO 排名、流量、backlink、发布或平台审核已经发生。
- 真实 Sorftime 查询、ASIN 抽样、评论采样、社媒监听、平台导出或生产告警已经发生。
- 真实公司报告、live source verification、模型训练、模型表现、部署审批或当前技术研究状态已经成立。
- Tech pack 输出已证明可制造性、样品通过、合规通过、成本可行或量产准备。

## 2. 覆盖对象

| Skill | Golden Fixture File | Contract Focus |
|---|---|---|
| `cbec-etsy-seo-optimizer` | `skills/cbec-etsy-seo-optimizer/tests/cases/momcozy-etsy-listing-keyword-refresh/golden-fixture.json` | Etsy 关键词、标签、平台排名边界 |
| `cbec-intelligence-radar` | `skills/cbec-intelligence-radar/tests/cases/claude-skills-weekly-signal-brief/golden-fixture.json` | 信号分级、latest 禁止、live weekly 边界 |
| `cbec-tech-pack-generator` | `skills/cbec-tech-pack-generator/tests/cases/momcozy-soft-goods-tech-pack-brief/golden-fixture.json` | Tech pack、BOM、QC、可制造性边界 |
| `company-research` | `skills/company-research/tests/cases/simulated-company-partnership-brief/golden-fixture.json` | source tier、confidence、真实公司报告边界 |
| `da-amazon-sorftime-research` | `skills/da-amazon-sorftime-research/tests/cases/momcozy-sorftime-category-baseline/golden-fixture.json` | Sorftime 类目基线、ASIN/评论补证 |
| `da-ecommerce-ml-modeling-advisor` | `skills/da-ecommerce-ml-modeling-advisor/tests/cases/momcozy-repurchase-modeling-plan/golden-fixture.json` | 正样本、泄漏排除、训练/部署边界 |
| `da-social-sentiment-tracker` | `skills/da-social-sentiment-tracker/tests/cases/momcozy-social-sentiment-shift-watch/golden-fixture.json` | 社媒情绪、平台信号、监听边界 |
| `lute-llm-tech-research` | `skills/lute-llm-tech-research/tests/cases/cursor-skills-source-triage-brief/golden-fixture.json` | source triage、社媒声明不可作证据 |
| `seo-competitor-analyzer` | `skills/seo-competitor-analyzer/tests/cases/dtc-keyword-gap-brief/golden-fixture.json` | keyword gap、SERP 边界、竞品命名边界 |
| `seo-content-optimizer` | `skills/seo-content-optimizer/tests/cases/momcozy-content-refresh-brief/golden-fixture.json` | 内容 brief、claim guardrail、发布边界 |

## 3. 测试增强

每个对象的 Python 回归测试新增或扩展 `golden-fixture.json` 解析检查：

- 已有 case regression 的对象：新增 golden fixture 契约断言。
- 只有脚本测试的对象：新增 case regression，覆盖 `validation.json`、`scenario-output.md` 和 `golden-fixture.json`。

定向验证：

```bash
python3 -m pytest -q \
  skills/cbec-etsy-seo-optimizer/tests/test_cbec_etsy_seo_optimizer_case_regressions.py \
  skills/cbec-intelligence-radar/tests/test_cbec_intelligence_radar_case_regressions.py \
  skills/cbec-tech-pack-generator/tests/test_cbec_tech_pack_generator_case_regressions.py \
  skills/company-research/tests/test_company_research_case_regressions.py \
  skills/da-amazon-sorftime-research/tests/test_da_amazon_sorftime_research_case_regressions.py \
  skills/da-ecommerce-ml-modeling-advisor/tests/test_da_ecommerce_ml_modeling_advisor_case_regressions.py \
  skills/da-social-sentiment-tracker/tests/test_da_social_sentiment_tracker_case_regressions.py \
  skills/lute-llm-tech-research/tests/test_lute_llm_tech_research_case_regressions.py \
  skills/seo-competitor-analyzer/tests/test_seo_competitor_analyzer_case_regressions.py \
  skills/seo-content-optimizer/tests/test_seo_content_optimizer_case_regressions.py
```

结果：`30 passed`。

## 4. 下一步

Batch 9-J 应处理剩余知识工程、Skill 系统管理、物流追踪和供应链 Hub 长尾对象。完成后，golden fixture 缺口应从 11 继续向 0 收敛。
