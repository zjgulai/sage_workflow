---
title: Skill 案例资产 L3 回归提升 Batch 8-G
doc_type: workflow
module: skills-governance
topic: l3-case-asset-regressions-batch8g
status: stable
created: 2026-06-12
updated: 2026-06-12
owner: self
source: human+ai
---

# Skill 案例资产 L3 回归提升 Batch 8-G

## 1. 证据边界

本文件记录最后 10 个品牌、创意、文案、邮件、广告和社媒类 Skill 的 L3 回归提升。

证据等级：`L2-fixture-or-dry-run` 加本地 Python 回归测试。覆盖报告中按项目口径计为 L3。

本批次证明：

- 对应 Skill 的 `tests/cases/{case-slug}/validation.json` 字段可被本地测试读取并校验。
- 对应 Skill 的 `scenario-output.md` 保留关键结构、claim guardrail、no-send、no-publish 或 no-live-action 标记。
- `validation.json` 中引用的 `examples/*success-case*stable.md` 文件真实存在。
- 所有新增测试可在本地 deterministic fixture 上重复运行。
- 项目内 81 个正式 Skill 均已有案例资产、success-case 和 Python 回归测试覆盖。

本批次不证明：

- 品牌语调、Logo、视频 hook、广告创意、邮件文案、社媒内容或销售文案已经通过人工品牌评审。
- 真实广告账户、邮件平台、CMS、社媒平台、CRM、Listing 或外部系统已经执行写入。
- 真实用户证言、真实 UGC、真实达人合作、真实投放效果、真实平台表现或真实转化提升已经存在。
- 真实客户证据、生产只读观察、授权 live side effect 或审批通过已经存在。

## 2. 覆盖对象

| Skill | Test File | Regression Focus |
|---|---|---|
| `bm-brand-voice-extractor` | `skills/bm-brand-voice-extractor/tests/test_bm_brand_voice_extractor_case_regressions.py` | Brand voice 案例 validation、医学/过度承诺禁忌标记、success-case 链接 |
| `bm-marketing-content-suite` | `skills/bm-marketing-content-suite/tests/test_bm_marketing_content_suite_case_regressions.py` | Launch content pack 案例 validation、概念脚本与医疗承诺边界、success-case 链接 |
| `bm-viral-video-analyzer` | `skills/bm-viral-video-analyzer/tests/test_bm_viral_video_analyzer_case_regressions.py` | Short video hook 案例 validation、虚拟分析与平台表现边界、success-case 链接 |
| `cbec-logo-designer` | `skills/cbec-logo-designer/tests/test_cbec_logo_designer_case_regressions.py` | Logo direction brief 案例 validation、handoff/legal boundary、success-case 链接 |
| `mkt-ad-creative` | `skills/mkt-ad-creative/tests/test_mkt_ad_creative_case_regressions.py` | TikTok/Meta creative 案例 validation、人工审核与 dry-run 边界、success-case 链接 |
| `mkt-cold-email` | `skills/mkt-cold-email/tests/test_mkt_cold_email_case_regressions.py` | Cold email sequence 案例 validation、no-send 与停止条件、success-case 链接 |
| `mkt-copywriting` | `skills/mkt-copywriting/tests/test_mkt_copywriting_case_regressions.py` | Product page copy 案例 validation、claim review 与 no-publish 边界、success-case 链接 |
| `mkt-email-sequence` | `skills/mkt-email-sequence/tests/test_mkt_email_sequence_case_regressions.py` | Retention flow 案例 validation、automation brief 与 no-send 边界、success-case 链接 |
| `mkt-paid-ads` | `skills/mkt-paid-ads/tests/test_mkt_paid_ads_case_regressions.py` | PPC reallocation 案例 validation、approval 与 no automated update 边界、success-case 链接 |
| `mkt-social-content` | `skills/mkt-social-content/tests/test_mkt_social_content_case_regressions.py` | Social content calendar 案例 validation、no-publish/UGC 边界、success-case 链接 |

## 3. 候选筛选原则

本批次选择标准：

- 属于剩余 L2 队列，且已有 `tests/cases/{case-slug}/validation.json`。
- 已有 `examples/*success-case*stable.md`。
- `scenario-output.md` 中存在稳定结构字段、claim guardrail、no-send、no-publish、approval 或 no-live-action 标记。
- 虽然输出质量需要人工判断，但案例资产可通过结构契约和边界声明做低脆弱度回归。

本批次不把 Python 测试当作创意质量评审。测试只负责阻止案例资产缺字段、断链、越级宣传或丢失关键 guardrail。

## 4. 审计结果

Batch 8-G 执行后：

| 指标 | 数量 |
|---|---:|
| 正式 Skill 总数 | 81 |
| 有 success-case 的 Skill | 81 |
| 有 `tests/cases` 的 Skill | 81 |
| 有 Python 回归测试的 Skill | 81 |
| Gate issues | 0 |

覆盖等级：

| Level | 数量 |
|---|---:|
| L0 | 0 |
| L1 | 0 |
| L2 | 0 |
| L3 | 81 |
| missing | 0 |

## 5. 本地验证

已通过的定向测试：

```bash
python3 -m pytest -q \
  skills/bm-brand-voice-extractor/tests/test_bm_brand_voice_extractor_case_regressions.py \
  skills/bm-marketing-content-suite/tests/test_bm_marketing_content_suite_case_regressions.py \
  skills/bm-viral-video-analyzer/tests/test_bm_viral_video_analyzer_case_regressions.py \
  skills/cbec-logo-designer/tests/test_cbec_logo_designer_case_regressions.py \
  skills/mkt-ad-creative/tests/test_mkt_ad_creative_case_regressions.py \
  skills/mkt-cold-email/tests/test_mkt_cold_email_case_regressions.py \
  skills/mkt-copywriting/tests/test_mkt_copywriting_case_regressions.py \
  skills/mkt-email-sequence/tests/test_mkt_email_sequence_case_regressions.py \
  skills/mkt-paid-ads/tests/test_mkt_paid_ads_case_regressions.py \
  skills/mkt-social-content/tests/test_mkt_social_content_case_regressions.py
```

结果：`20 passed`。

覆盖审计：

```bash
python3 layout/scripts/audit_skill_case_coverage.py --strict --json
```

结果：`total_skills=81`、`with_case_tests=81`、`with_success_cases=81`、`with_py_tests=81`、`L3=81`、`L2=0`、`issue_count=0`。

## 6. 下一步

L3 覆盖扩容已完成。下一阶段不再是补“有没有测试”，而是提升证据等级和测试质量：

- 为高价值 Skill 增加结构化 schema、golden fixture 和更细粒度断言。
- 对品牌、创意和文案类 Skill 增加人工评审 rubric 与 reviewer 工作流。
- 对发送、投放、发布、外部平台或生产数据相关 Skill 增加 fail-closed gate，不在缺少授权时执行 live side effect。
- 只有出现生产只读观察或授权 live 记录时，才允许从本地 L3 继续升级到更高证据等级。
