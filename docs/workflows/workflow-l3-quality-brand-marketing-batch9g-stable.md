---
title: Skill L3 质量增强 Batch 9-G
doc_type: workflow
module: skills-governance
topic: l3-quality-brand-marketing-batch9g
status: stable
created: 2026-06-12
updated: 2026-06-12
owner: self
source: human+ai
---

# Skill L3 质量增强 Batch 9-G

## 1. 证据边界

Batch 9-G 是后 L3 阶段的第七批质量增强。本批不提升覆盖等级，因为 81 个正式 Skill 已全部达到项目口径 L3；本批目标是降低品牌语调、营销内容、短视频分析、Logo 简报、广告创意、产品页文案、邮件流、Launch 计划、营销 Hub 路由和社媒日历的结构契约债务。

证据等级仍为 `L2-fixture-or-dry-run` 加本地 Python 回归测试。

本批次证明：

- 10 个品牌与营销内容案例目录均新增 `golden-fixture.json`。
- golden fixture 固定 required output fields、contract rules、failure modes、forbidden claims 和 evidence boundary。
- 对应 Python 回归测试会解析 golden fixture，校验 skill/case/evidence 绑定、关键字段、内容契约、发布边界、禁止声明和证据边界。
- 自动化测试能防止后续把主观内容类案例回归降级为只检查少量文本标记或 review rubric 存在性。

本批次不证明：

- 品牌语调已获批准、Logo 商标可用、设计资产已交付或品牌法律审查已经完成。
- 真实广告账户、邮件平台、CMS、社媒账号、Launch campaign 或营销 Hub 子流程已经执行。
- 真实平台数据、视频表现、广告投放、邮件发送、社媒发布、UGC、达人合作、转化提升或 campaign success 已经成立。

## 2. 覆盖对象

| Skill | Golden Fixture File | Contract Focus |
|---|---|---|
| `bm-brand-voice-extractor` | `skills/bm-brand-voice-extractor/tests/cases/momcozy-care-confidence-voice-guide/golden-fixture.json` | 品牌人格、语调维度、禁忌语 |
| `bm-marketing-content-suite` | `skills/bm-marketing-content-suite/tests/cases/momcozy-launch-content-pack/golden-fixture.json` | 多渠道内容包、概念脚本、发布边界 |
| `bm-viral-video-analyzer` | `skills/bm-viral-video-analyzer/tests/cases/momcozy-short-video-hook-pattern-review/golden-fixture.json` | Hook taxonomy、前三秒风险、平台表现边界 |
| `cbec-logo-designer` | `skills/cbec-logo-designer/tests/cases/momcozy-brand-logo-direction-brief/golden-fixture.json` | Logo 方向、handoff checklist、法律审查 |
| `mkt-ad-creative` | `skills/mkt-ad-creative/tests/cases/momcozy-tiktok-meta-ad-creative-drill/golden-fixture.json` | 广告创意、人工审核、真实账户边界 |
| `mkt-copywriting` | `skills/mkt-copywriting/tests/cases/momcozy-product-page-copy-refresh/golden-fixture.json` | 产品页文案、claim review、发布边界 |
| `mkt-email-sequence` | `skills/mkt-email-sequence/tests/cases/momcozy-post-purchase-retention-flow/golden-fixture.json` | 邮件节奏、CRM 同意、no-send 边界 |
| `mkt-launch-strategy` | `skills/mkt-launch-strategy/tests/cases/thirty-day-launch-experiment-plan/golden-fixture.json` | 30 天计划、实验指标、live spend 边界 |
| `mkt-main-hub` | `skills/mkt-main-hub/tests/cases/momcozy-multi-channel-marketing-routing/golden-fixture.json` | 子 Skill 路由、依赖顺序、live action 边界 |
| `mkt-social-content` | `skills/mkt-social-content/tests/cases/momcozy-social-content-calendar-drill/golden-fixture.json` | 社媒日历、UGC 边界、发布边界 |

## 3. 测试增强

每个对象的 Python 回归测试从 3 个检查点扩展为 4 个检查点：

- `validation.json` 契约和 success-case 链接。
- `scenario-output.md` 的关键业务与边界标记。
- `review-rubric.md` 或 `approval-gate.md` 的 fail-closed 规则。
- `golden-fixture.json` 的字段、规则、失败模式、禁止声明和证据边界。

定向验证：

```bash
python3 -m pytest -q \
  skills/bm-brand-voice-extractor/tests/test_bm_brand_voice_extractor_case_regressions.py \
  skills/bm-marketing-content-suite/tests/test_bm_marketing_content_suite_case_regressions.py \
  skills/bm-viral-video-analyzer/tests/test_bm_viral_video_analyzer_case_regressions.py \
  skills/cbec-logo-designer/tests/test_cbec_logo_designer_case_regressions.py \
  skills/mkt-ad-creative/tests/test_mkt_ad_creative_case_regressions.py \
  skills/mkt-copywriting/tests/test_mkt_copywriting_case_regressions.py \
  skills/mkt-email-sequence/tests/test_mkt_email_sequence_case_regressions.py \
  skills/mkt-launch-strategy/tests/test_mkt_launch_strategy_case_regressions.py \
  skills/mkt-main-hub/tests/test_mkt_main_hub_case_regressions.py \
  skills/mkt-social-content/tests/test_mkt_social_content_case_regressions.py
```

结果：`40 passed`。

## 4. 下一步

Batch 9-H 应继续处理剩余运营、供应链、调研、SEO/平台、系统管理和知识工程长尾对象。优先选择仍没有 golden fixture 的案例目录，把可判定的输出字段、审批边界、证据来源、失败模式和禁止声明提升为可解析 contract。
