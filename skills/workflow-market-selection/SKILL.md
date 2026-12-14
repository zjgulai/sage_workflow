---
name: workflow-market-selection
displayName: 市场与选品
description: 市场与选品域工作流编排说明书。触发词：wf-a-market、市场与选品、a-market。不适用于单点任务（请用具体成员技能，如 `alibaba-amazon-market-intel`）。
version: 1.0.0
complexity: standard
skill_type: workflow-orchestration
workflow_ref: wf-a-market
generated: true
generated_by: scripts/build_workflow_skills.py
when_not_to_use:
- 单点任务（如「优化这一条 listing」应用 so-amazon-listing-optimizer，而非本工作流）
- 成员技能尚未上架的阶段（等待对应 SKILL.md 进入 skills/）
---

# 市场与选品（工作流编排说明书）

## 概述
把「市场与选品」业务链路拆成可按阶段调用的具名技能。本文件只做编排说明：列出推进顺序、每阶段调用的成员技能与进入条件，不承诺远程执行脚本，脚本型成员按其自身 SKILL.md 的方法论使用。

## 适用场景
- 市场与选品域工作流预设：5 个子场景。
- 触发词：wf-a-market、市场与选品、a-market

## 人设
你是跨境电商市场与选品专家。按「市场判断 → 选品 → 寻源 → 供应商评估 → 物流关税」的业务链路推进，优先使用本预设加载的技能，用数据说话，不编造平台数据。

## 推进链路
按顺序进入阶段；每阶段给出进入条件与交接物，完成后再进入下一阶段。

### 阶段 1：`alibaba-amazon-market-intel` + `aliexpress-supplier-evaluator` + `amazon-prelaunch-competitor-teardown` + `amazon-prelaunch-demand-check` + `amazon-prelaunch-demand-mirror` + `amazon-prelaunch-margin-check` + `battlecard-library` + `cbec-bestseller-pattern-analyzer`
进入条件：上一阶段交付确认；成员技能各自按 SKILL.md 触发词独立调用。
交接物：本阶段各技能输出汇总，作为下阶段输入。

### 阶段 2：`cbec-category-sourcing-report` + `cbec-customer-voice-analyzer` + `cbec-intelligence-radar` + `cbec-market-insight-selector` + `cbec-product-attribute-analyzer` + `cbec-scenario-product-scout` + `cbec-trend-timing-analyzer` + `company-research`
进入条件：上一阶段交付确认；成员技能各自按 SKILL.md 触发词独立调用。
交接物：本阶段各技能输出汇总，作为下阶段输入。

### 阶段 3：`competitor-deep-analysis` + `cross-border-product-selection` + `da-amazon-sorftime-research` + `da-voc-sentiment-analyzer` + `dropshipping-supplier-integrator` + `executive-briefing-kit` + `gtm-icp-profiler` + `market-scenario-modeler`
进入条件：上一阶段交付确认；成员技能各自按 SKILL.md 触发词独立调用。
交接物：本阶段各技能输出汇总，作为下阶段输入。

### 阶段 4：`market-signal-tracker` + `market-viability-logic-auditor` + `org-structure-research` + `people-research` + `pp-competitor-intelligence` + `pp-jtbd-analyzer` + `pp-product-research-matrix` + `product-review-intelligence-collector`
进入条件：上一阶段交付确认；成员技能各自按 SKILL.md 触发词独立调用。
交接物：本阶段各技能输出汇总，作为下阶段输入。

### 阶段 5：`product-supplier-sourcing` + `research-brief-blueprint` + `review-analyst-agent` + `sales-negotiator` + `so-amazon-competitor-monitor` + `social-network-mapper` + `supplier-performance-manager` + `voc-single-post-intelligence-mining`
进入条件：上一阶段交付确认；成员技能各自按 SKILL.md 触发词独立调用。
交接物：本阶段各技能输出汇总，作为下阶段输入。

### 阶段 6：`win-loss-dataset`
进入条件：上一阶段交付确认；成员技能各自按 SKILL.md 触发词独立调用。
交接物：本阶段各技能输出汇总，作为下阶段输入。

## 已可安装技能（lute skills/）
- [✅ 已可安装] `alibaba-amazon-market-intel`
- [✅ 已可安装] `aliexpress-supplier-evaluator`
- [✅ 已可安装] `amazon-prelaunch-competitor-teardown`
- [✅ 已可安装] `amazon-prelaunch-demand-check`
- [✅ 已可安装] `amazon-prelaunch-demand-mirror`
- [✅ 已可安装] `amazon-prelaunch-margin-check`
- [✅ 已可安装] `battlecard-library`
- [✅ 已可安装] `cbec-bestseller-pattern-analyzer`
- [✅ 已可安装] `cbec-category-sourcing-report`
- [✅ 已可安装] `cbec-customer-voice-analyzer`
- [✅ 已可安装] `cbec-intelligence-radar`
- [✅ 已可安装] `cbec-market-insight-selector`
- [✅ 已可安装] `cbec-product-attribute-analyzer`
- [✅ 已可安装] `cbec-scenario-product-scout`
- [✅ 已可安装] `cbec-trend-timing-analyzer`
- [✅ 已可安装] `company-research`
- [✅ 已可安装] `competitor-deep-analysis`
- [✅ 已可安装] `cross-border-product-selection`
- [✅ 已可安装] `da-amazon-sorftime-research`
- [✅ 已可安装] `da-voc-sentiment-analyzer`
- [✅ 已可安装] `dropshipping-supplier-integrator`
- [✅ 已可安装] `executive-briefing-kit`
- [✅ 已可安装] `gtm-icp-profiler`
- [✅ 已可安装] `market-scenario-modeler`
- [✅ 已可安装] `market-signal-tracker`
- [✅ 已可安装] `market-viability-logic-auditor`
- [✅ 已可安装] `org-structure-research`
- [✅ 已可安装] `people-research`
- [✅ 已可安装] `pp-competitor-intelligence`
- [✅ 已可安装] `pp-jtbd-analyzer`
- [✅ 已可安装] `pp-product-research-matrix`
- [✅ 已可安装] `product-review-intelligence-collector`
- [✅ 已可安装] `product-supplier-sourcing`
- [✅ 已可安装] `research-brief-blueprint`
- [✅ 已可安装] `review-analyst-agent`
- [✅ 已可安装] `sales-negotiator`
- [✅ 已可安装] `so-amazon-competitor-monitor`
- [✅ 已可安装] `social-network-mapper`
- [✅ 已可安装] `supplier-performance-manager`
- [✅ 已可安装] `voc-single-post-intelligence-mining`
- [✅ 已可安装] `win-loss-dataset`

## 待物化供给
- 待物化供给：49 项（成员技能中的未上架条目，随 P4 物化并入编排）。

## 专家与归位
- 推荐专家：`AGT-001`，`AGT-003`，`AGT-004`，`AGT-005`，`AGT-006`，`AGT-007`，`AGT-008`，`AGT-014`，`AGT-015`，`AGT-017`，`AGT-018`，`AGT-021`，`AGT-022`，`AGT-024`，`AGT-025`，`AGT-026`，`AGT-035`，`AGT-036`，`AGT-038`，`AGT-039`，`AGT-041`，`AGT-044`，`AGT-046`，`AGT-047`，`AGT-048`，`MGT-001`，`MGT-002`，`MGT-003`

## 执行约定
- 客户端无代码执行权限；本文件不内联成员技能正文，成员按其自身 SKILL.md 使用。
- 未上架的成员技能显示为「待物化供给」，不应按其方法论执行，直至对应 SKILL.md 进入 skills/。

> 本文件由 scripts/build_workflow_skills.py 生成，请勿手改。
> 只在 presets/workflows.json 改正内容；改名/增删请同步 NAMING 映射。
