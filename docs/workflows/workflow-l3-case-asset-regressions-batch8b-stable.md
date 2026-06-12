---
title: Skill 案例资产 L3 回归提升 Batch 8-B
doc_type: workflow
module: skills-governance
topic: l3-case-asset-regressions-batch8b
status: stable
created: 2026-06-12
updated: 2026-06-12
owner: self
source: human+ai
---

# Skill 案例资产 L3 回归提升 Batch 8-B

## 1. 证据边界

本文件记录 10 个选品、供应链、SEO 路由和 Amazon 运营类 Skill 的 L3 回归提升。

证据等级：`L2-fixture-or-dry-run` 加本地 Python 回归测试。覆盖报告中按项目口径计为 L3。

本批次证明：

- 对应 Skill 的 `tests/cases/{case-slug}/validation.json` 字段可被本地测试读取并校验。
- 对应 Skill 的 `scenario-output.md` 保留关键业务输出标记。
- `validation.json` 中引用的 `examples/*success-case*stable.md` 文件真实存在。
- 所有新增测试可在本地 deterministic fixture 上重复运行。

本批次不证明：

- 真实订单、广告、SEO、物流、库存、竞品或平台数据已被读取。
- 真实下单、订舱、补货、Listing 发布、竞品抓取或外部系统写入已经发生。
- 真实客户收益、生产恢复或外部业务效果已经验证。

## 2. 覆盖对象

| Skill | Test File | Regression Focus |
|---|---|---|
| `pp-product-research-matrix` | `skills/pp-product-research-matrix/tests/test_pp_product_research_matrix_case_regressions.py` | 选品评分案例 validation、输出标记、success-case 链接 |
| `pp-jtbd-analyzer` | `skills/pp-jtbd-analyzer/tests/test_pp_jtbd_analyzer_case_regressions.py` | JTBD 案例 validation、输出标记、success-case 链接 |
| `pp-competitor-intelligence` | `skills/pp-competitor-intelligence/tests/test_pp_competitor_intelligence_case_regressions.py` | 竞品简报案例 validation、输出标记、success-case 链接 |
| `scm-inventory-forecaster` | `skills/scm-inventory-forecaster/tests/test_scm_inventory_forecaster_case_regressions.py` | 补货阈值案例 validation、输出标记、success-case 链接 |
| `scm-logistics-optimizer` | `skills/scm-logistics-optimizer/tests/test_scm_logistics_optimizer_case_regressions.py` | 运输路线案例 validation、输出标记、success-case 链接 |
| `scm-logistics-tracker` | `skills/scm-logistics-tracker/tests/test_scm_logistics_tracker_case_regressions.py` | 物流异常队列案例 validation、输出标记、success-case 链接 |
| `scm-main-hub` | `skills/scm-main-hub/tests/test_scm_main_hub_case_regressions.py` | 供应链路由案例 validation、输出标记、success-case 链接 |
| `seo-main-hub` | `skills/seo-main-hub/tests/test_seo_main_hub_case_regressions.py` | SEO 工作流路由案例 validation、输出标记、success-case 链接 |
| `so-amazon-competitor-monitor` | `skills/so-amazon-competitor-monitor/tests/test_so_amazon_competitor_monitor_case_regressions.py` | Amazon 竞品监控案例 validation、输出标记、success-case 链接 |
| `so-multi-platform-listing-generator` | `skills/so-multi-platform-listing-generator/tests/test_so_multi_platform_listing_generator_case_regressions.py` | 多平台 Listing 适配案例 validation、输出标记、success-case 链接 |

## 3. 候选筛选原则

本批次选择标准：

- 已有 `tests/cases/{case-slug}/validation.json`。
- 已有 `examples/*success-case*stable.md`。
- `scenario-output.md` 中存在稳定业务标记，可做低脆弱度断言。
- Skill 属于选品、供应链、SEO 路由或平台运营，较适合本地结构回归。

本批次暂缓：

- 纯品牌声量、创意方向、长文战略或主观写作类 Skill。
- 无稳定字段、无固定输出结构或只能靠人工审美判断的 Skill。

## 4. 审计结果

Batch 8-B 执行后：

| 指标 | 数量 |
|---|---:|
| 正式 Skill 总数 | 81 |
| 有 success-case 的 Skill | 81 |
| 有 `tests/cases` 的 Skill | 81 |
| 有 Python 回归测试的 Skill | 31 |
| Gate issues | 0 |

覆盖等级：

| Level | 数量 |
|---|---:|
| L0 | 0 |
| L1 | 0 |
| L2 | 50 |
| L3 | 31 |
| missing | 0 |

## 5. 本地验证

已通过的定向测试：

```bash
python3 -m pytest -q \
  skills/pp-product-research-matrix/tests/test_pp_product_research_matrix_case_regressions.py \
  skills/pp-jtbd-analyzer/tests/test_pp_jtbd_analyzer_case_regressions.py \
  skills/pp-competitor-intelligence/tests/test_pp_competitor_intelligence_case_regressions.py \
  skills/scm-inventory-forecaster/tests/test_scm_inventory_forecaster_case_regressions.py \
  skills/scm-logistics-optimizer/tests/test_scm_logistics_optimizer_case_regressions.py \
  skills/scm-logistics-tracker/tests/test_scm_logistics_tracker_case_regressions.py \
  skills/scm-main-hub/tests/test_scm_main_hub_case_regressions.py \
  skills/seo-main-hub/tests/test_seo_main_hub_case_regressions.py \
  skills/so-amazon-competitor-monitor/tests/test_so_amazon_competitor_monitor_case_regressions.py \
  skills/so-multi-platform-listing-generator/tests/test_so_multi_platform_listing_generator_case_regressions.py
```

结果：`20 passed`。

覆盖审计：

```bash
python3 layout/scripts/audit_skill_case_coverage.py --strict --json
```

结果：`total_skills=81`、`with_case_tests=81`、`with_success_cases=81`、`with_py_tests=31`、`L3=31`、`issue_count=0`。

## 6. 下一步

下一批 L3 应优先处理仍停留在 L2、但有明确结构判断价值的知识工程、文档处理、数据洞察和路由类 Skill。继续暂缓纯创意和主观文案 Skill，除非先定义稳定的输出 schema 或验收字段。
