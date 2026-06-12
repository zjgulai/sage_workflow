---
title: 核心链路 L1 到 L2 案例深化 Batch 6-A
doc_type: workflow
module: skills-governance
topic: l1-to-l2-core-chain-cases-batch6a
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# 核心链路 L1 到 L2 案例深化 Batch 6-A

## 1. 证据边界

本文件记录 10 个高价值 L1 Skill 的 L2 案例深化。本批次只补 `tests/cases`，复用既有 success-case。

证据等级：`L2-fixture-or-dry-run`。

本批次证明：

- 10 个主链路 Skill 已从仅有 momcozy 输出或 success-case，提升到有 `tests/cases` 闭环。
- 每个 validation 指向既有 success-case，避免重复成功案例文档。
- 案例均保留输入、输出、验收、优化记录和证据边界。

本批次不证明：

- 已执行真实 Amazon Listing 修改、广告账户操作、外联发送、DTC 发布或真实用户调研。
- 虚拟评分、预算、评论、ICP 或 KPI 已被真实业务验证。

## 2. 覆盖对象

| Skill | Case Topic | Reused Success Case | Evidence Focus |
|---|---|---|---|
| `pp-product-research-matrix` | `momcozy-product-selection-scorecard-drill` | `examples/pp-product-research-matrix-success-case-product-selection-scorecard-stable.md` | 输出评分矩阵、权重假设、Go/Watch/Hold 队列和缺失数据清单。 |
| `pp-jtbd-analyzer` | `momcozy-feeding-routine-jtbd-map` | `examples/pp-jtbd-analyzer-success-case-product-selection-demand-validation-stable.md` | 输出 Jobs、情境触发、痛点收益、替代方案、机会假设和真实验证问题。 |
| `da-voc-sentiment-analyzer` | `momcozy-review-priority-matrix` | `examples/da-voc-sentiment-analyzer-success-case-product-selection-voc-risk-stable.md` | 输出情绪概览、aspect sentiment、top complaints、top praise、feature requests 和 action plan。 |
| `gtm-gtm-strategy-planner` | `momcozy-amazon-dtc-launch-roadmap` | `examples/gtm-gtm-strategy-planner-success-case-launch-gtm-roadmap-stable.md` | 输出阶段路线图、渠道打法、预算假设、KPI 和风险门禁。 |
| `gtm-icp-profiler` | `momcozy-postpartum-icp-segmentation` | `examples/gtm-icp-profiler-success-case-launch-icp-card-stable.md` | 输出 ICP 卡片、排除人群、购买动机、渠道建议和证据缺口。 |
| `bm-brand-voice-extractor` | `momcozy-care-confidence-voice-guide` | `examples/bm-brand-voice-extractor-success-case-launch-brand-voice-stable.md` | 输出品牌人格、语调维度、用词规范、禁忌和应用示例。 |
| `bm-marketing-content-suite` | `momcozy-launch-content-pack` | `examples/bm-marketing-content-suite-success-case-launch-content-suite-stable.md` | 输出广告、社媒、邮件、落地页和视频脚本的结构化内容包。 |
| `gtm-outreach-automation` | `momcozy-creator-outreach-cadence` | `examples/gtm-outreach-automation-success-case-launch-outreach-queue-stable.md` | 输出目标筛选、个性化变量、首封消息、跟进节奏、停止条件和追踪表。 |
| `so-amazon-listing-optimizer` | `momcozy-listing-fix-priority-queue` | `examples/so-amazon-listing-optimizer-success-case-operations-listing-fixes-stable.md` | 输出标题、Bullet、A+、Backend Keywords 和修复优先级。 |
| `so-amazon-ppc-analyzer` | `momcozy-ppc-waste-and-scale-audit` | `examples/so-amazon-ppc-analyzer-success-case-operations-ppc-waste-cuts-stable.md` | 输出健康评分、浪费词、高绩效词、否定词候选、预算重分配和禁止声明。 |

## 3. 下一步

下一批继续从覆盖报告的 L1 队列中选择 10 个高价值对象，优先补供应链、SEO、内容生成和价格监控类 `tests/cases`。对于已有脚本的 L3 Skill，补人工案例时继续保留 L3 证据边界，不把单元测试等同于真实生产执行。
