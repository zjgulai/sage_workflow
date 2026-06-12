---
title: Skill 案例资产 L3 回归提升 Batch 8-F
doc_type: workflow
module: skills-governance
topic: l3-case-asset-regressions-batch8f
status: stable
created: 2026-06-12
updated: 2026-06-12
owner: self
source: human+ai
---

# Skill 案例资产 L3 回归提升 Batch 8-F

## 1. 证据边界

本文件记录 10 个边界可控的营销、GTM、跨境产品与研究类 Skill 的 L3 回归提升。

证据等级：`L2-fixture-or-dry-run` 加本地 Python 回归测试。覆盖报告中按项目口径计为 L3。

本批次证明：

- 对应 Skill 的 `tests/cases/{case-slug}/validation.json` 字段可被本地测试读取并校验。
- 对应 Skill 的 `scenario-output.md` 保留关键业务、边界和证据标记。
- `validation.json` 中引用的 `examples/*success-case*stable.md` 文件真实存在。
- 所有新增测试可在本地 deterministic fixture 上重复运行。

本批次不证明：

- 真实邮件、DM、广告投放、CMS 发布、Listing 发布或外部系统写入已经发生。
- 真实 Etsy、Amazon、DTC、CRM、广告后台、供应商、样品测试或平台日志已经被读取。
- 真实市场排名、真实转化提升、真实用户需求、真实购买意愿、可制造性或业务收益已经验证。
- 真实客户证据、生产只读观察、授权 live side effect 或审批通过已经存在。

## 2. 覆盖对象

| Skill | Test File | Regression Focus |
|---|---|---|
| `gtm-outreach-automation` | `skills/gtm-outreach-automation/tests/test_gtm_outreach_automation_case_regressions.py` | Creator outreach cadence 案例 validation、no-send 输出标记、success-case 链接 |
| `lute-llm-tech-research` | `skills/lute-llm-tech-research/tests/test_lute_llm_tech_research_case_regressions.py` | Source triage brief 案例 validation、source confidence 标记、success-case 链接 |
| `cbec-etsy-seo-optimizer` | `skills/cbec-etsy-seo-optimizer/tests/test_cbec_etsy_seo_optimizer_case_regressions.py` | Etsy keyword refresh 案例 validation、平台结果边界标记、success-case 链接 |
| `cbec-tech-pack-generator` | `skills/cbec-tech-pack-generator/tests/test_cbec_tech_pack_generator_case_regressions.py` | Soft goods tech pack 案例 validation、BOM/QC 边界标记、success-case 链接 |
| `cbec-scenario-product-scout` | `skills/cbec-scenario-product-scout/tests/test_cbec_scenario_product_scout_case_regressions.py` | Micro scenario opportunity 案例 validation、需求验证边界标记、success-case 链接 |
| `cbec-ai-product-designer` | `skills/cbec-ai-product-designer/tests/test_cbec_ai_product_designer_case_regressions.py` | Product concept 案例 validation、概念验证边界标记、success-case 链接 |
| `mkt-cro-optimization` | `skills/mkt-cro-optimization/tests/test_mkt_cro_optimization_case_regressions.py` | Landing page CRO 案例 validation、实验结果边界标记、success-case 链接 |
| `mkt-competitor-alternatives` | `skills/mkt-competitor-alternatives/tests/test_mkt_competitor_alternatives_case_regressions.py` | Competitor alternative 案例 validation、比较声明边界标记、success-case 链接 |
| `mkt-launch-strategy` | `skills/mkt-launch-strategy/tests/test_mkt_launch_strategy_case_regressions.py` | 30-day launch plan 案例 validation、no-live-spend guardrail、success-case 链接 |
| `mkt-main-hub` | `skills/mkt-main-hub/tests/test_mkt_main_hub_case_regressions.py` | Marketing hub routing 案例 validation、子 Skill 路由边界标记、success-case 链接 |

## 3. 候选筛选原则

本批次选择标准：

- 已有 `tests/cases/{case-slug}/validation.json`。
- 已有 `examples/*success-case*stable.md`。
- `scenario-output.md` 中存在稳定业务字段、no-send、no-live、no-proof、source confidence 或 guardrail 标记。
- Skill 虽包含营销和产品策略输出，但可以通过边界声明、路由字段、实验字段或 source log 做低脆弱度回归。

本批次暂缓：

- 品牌声量、品牌内容套件、病毒视频分析、Logo、广告创意、冷邮件、文案、邮件序列、付费广告和社媒内容类 Skill。
- 这些对象更依赖主观质量判断，进入 L3 前应补人工评审 rubric、结构化输出 schema 或更明确的 claim/asset boundary。

## 4. 审计结果

Batch 8-F 执行后：

| 指标 | 数量 |
|---|---:|
| 正式 Skill 总数 | 81 |
| 有 success-case 的 Skill | 81 |
| 有 `tests/cases` 的 Skill | 81 |
| 有 Python 回归测试的 Skill | 71 |
| Gate issues | 0 |

覆盖等级：

| Level | 数量 |
|---|---:|
| L0 | 0 |
| L1 | 0 |
| L2 | 10 |
| L3 | 71 |
| missing | 0 |

## 5. 本地验证

已通过的定向测试：

```bash
python3 -m pytest -q \
  skills/gtm-outreach-automation/tests/test_gtm_outreach_automation_case_regressions.py \
  skills/lute-llm-tech-research/tests/test_lute_llm_tech_research_case_regressions.py \
  skills/cbec-etsy-seo-optimizer/tests/test_cbec_etsy_seo_optimizer_case_regressions.py \
  skills/cbec-tech-pack-generator/tests/test_cbec_tech_pack_generator_case_regressions.py \
  skills/cbec-scenario-product-scout/tests/test_cbec_scenario_product_scout_case_regressions.py \
  skills/cbec-ai-product-designer/tests/test_cbec_ai_product_designer_case_regressions.py \
  skills/mkt-cro-optimization/tests/test_mkt_cro_optimization_case_regressions.py \
  skills/mkt-competitor-alternatives/tests/test_mkt_competitor_alternatives_case_regressions.py \
  skills/mkt-launch-strategy/tests/test_mkt_launch_strategy_case_regressions.py \
  skills/mkt-main-hub/tests/test_mkt_main_hub_case_regressions.py
```

结果：`20 passed`。

覆盖审计：

```bash
python3 layout/scripts/audit_skill_case_coverage.py --strict --json
```

结果：`total_skills=81`、`with_case_tests=81`、`with_success_cases=81`、`with_py_tests=71`、`L3=71`、`L2=10`、`issue_count=0`。

## 6. 下一步

下一批是剩余 10 个强主观营销创意类 Skill。进入 L3 前先补可执行边界：人工评审 rubric、结构化输出 schema、claim safety checklist 或资产规格字段；否则 Python 回归只能检查文件存在，不能有效降低质量债务。
