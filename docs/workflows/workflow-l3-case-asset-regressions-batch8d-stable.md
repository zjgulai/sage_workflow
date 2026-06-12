---
title: Skill 案例资产 L3 回归提升 Batch 8-D
doc_type: workflow
module: skills-governance
topic: l3-case-asset-regressions-batch8d
status: stable
created: 2026-06-12
updated: 2026-06-12
owner: self
source: human+ai
---

# Skill 案例资产 L3 回归提升 Batch 8-D

## 1. 证据边界

本文件记录 10 个产品研究、数据洞察、GTM、SEO 与 VOC 分析类 Skill 的 L3 回归提升。

证据等级：`L2-fixture-or-dry-run` 加本地 Python 回归测试。覆盖报告中按项目口径计为 L3。

本批次证明：

- 对应 Skill 的 `tests/cases/{case-slug}/validation.json` 字段可被本地测试读取并校验。
- 对应 Skill 的 `scenario-output.md` 保留关键业务、边界和证据标记。
- `validation.json` 中引用的 `examples/*success-case*stable.md` 文件真实存在。
- 所有新增测试可在本地 deterministic fixture 上重复运行。

本批次不证明：

- 真实公司、商品页、订单、VOC、广告、SEO、CRM 或外部平台数据已经被读取。
- 真实市场进入、投放、页面发布、模型训练、SERP 验证或业务动作已经发生。
- 真实客户证据、生产只读观察、授权 live side effect 或业务收益已经验证。

## 2. 覆盖对象

| Skill | Test File | Regression Focus |
|---|---|---|
| `company-research` | `skills/company-research/tests/test_company_research_case_regressions.py` | 模拟公司合作简报 validation、输出标记、success-case 链接 |
| `cross-border-product-selection` | `skills/cross-border-product-selection/tests/test_cross_border_product_selection_case_regressions.py` | 授权页面 SKU 抽取案例 validation、输出标记、success-case 链接 |
| `da-ecom-insights` | `skills/da-ecom-insights/tests/test_da_ecom_insights_case_regressions.py` | 销售质量复盘案例 validation、输出标记、success-case 链接 |
| `da-ecommerce-ml-modeling-advisor` | `skills/da-ecommerce-ml-modeling-advisor/tests/test_da_ecommerce_ml_modeling_advisor_case_regressions.py` | 复购建模计划案例 validation、输出标记、success-case 链接 |
| `da-voc-sentiment-analyzer` | `skills/da-voc-sentiment-analyzer/tests/test_da_voc_sentiment_analyzer_case_regressions.py` | VOC 优先级矩阵案例 validation、输出标记、success-case 链接 |
| `gtm-gtm-strategy-planner` | `skills/gtm-gtm-strategy-planner/tests/test_gtm_gtm_strategy_planner_case_regressions.py` | Amazon+DTC 上市路线图案例 validation、输出标记、success-case 链接 |
| `gtm-icp-profiler` | `skills/gtm-icp-profiler/tests/test_gtm_icp_profiler_case_regressions.py` | 产后人群 ICP 分层案例 validation、输出标记、success-case 链接 |
| `seo-competitor-analyzer` | `skills/seo-competitor-analyzer/tests/test_seo_competitor_analyzer_case_regressions.py` | DTC 关键词差距简报案例 validation、输出标记、success-case 链接 |
| `seo-multilingual` | `skills/seo-multilingual/tests/test_seo_multilingual_case_regressions.py` | US/DE/FR hreflang 计划案例 validation、输出标记、success-case 链接 |
| `voc-single-post-intelligence-mining` | `skills/voc-single-post-intelligence-mining/tests/test_voc_single_post_intelligence_mining_case_regressions.py` | 论坛单帖 VOC 证据图案例 validation、输出标记、success-case 链接 |

## 3. 候选筛选原则

本批次选择标准：

- 已有 `tests/cases/{case-slug}/validation.json`。
- 已有 `examples/*success-case*stable.md`。
- `scenario-output.md` 中存在稳定业务字段、边界声明或证据标签，可做低脆弱度断言。
- Skill 属于产品研究、数据洞察、GTM、SEO 或 VOC 分析，比纯创意生成类更适合本地结构回归。

本批次暂缓：

- 纯创意、品牌、文案、社媒内容和营销自动化外部发送类 Skill。
- 缺少稳定 schema、关键字段或可重复结构标记的输出。

## 4. 审计结果

Batch 8-D 执行后：

| 指标 | 数量 |
|---|---:|
| 正式 Skill 总数 | 81 |
| 有 success-case 的 Skill | 81 |
| 有 `tests/cases` 的 Skill | 81 |
| 有 Python 回归测试的 Skill | 51 |
| Gate issues | 0 |

覆盖等级：

| Level | 数量 |
|---|---:|
| L0 | 0 |
| L1 | 0 |
| L2 | 30 |
| L3 | 51 |
| missing | 0 |

## 5. 本地验证

已通过的定向测试：

```bash
python3 -m pytest -q \
  skills/company-research/tests/test_company_research_case_regressions.py \
  skills/cross-border-product-selection/tests/test_cross_border_product_selection_case_regressions.py \
  skills/da-ecom-insights/tests/test_da_ecom_insights_case_regressions.py \
  skills/da-ecommerce-ml-modeling-advisor/tests/test_da_ecommerce_ml_modeling_advisor_case_regressions.py \
  skills/da-voc-sentiment-analyzer/tests/test_da_voc_sentiment_analyzer_case_regressions.py \
  skills/gtm-gtm-strategy-planner/tests/test_gtm_gtm_strategy_planner_case_regressions.py \
  skills/gtm-icp-profiler/tests/test_gtm_icp_profiler_case_regressions.py \
  skills/seo-competitor-analyzer/tests/test_seo_competitor_analyzer_case_regressions.py \
  skills/seo-multilingual/tests/test_seo_multilingual_case_regressions.py \
  skills/voc-single-post-intelligence-mining/tests/test_voc_single_post_intelligence_mining_case_regressions.py
```

结果：`20 passed`。

覆盖审计：

```bash
python3 layout/scripts/audit_skill_case_coverage.py --strict --json
```

结果：`total_skills=81`、`with_case_tests=81`、`with_success_cases=81`、`with_py_tests=51`、`L3=51`、`issue_count=0`。

## 6. 下一步

下一批 L3 应在剩余 L2 中优先处理仍能定义稳定边界的 GTM 外联、技术研究和跨境长尾分析类 Skill。纯创意和主观文案类 Skill 先定义 schema、评分字段或人工评审 rubrics，再进入 Python 回归批次。
