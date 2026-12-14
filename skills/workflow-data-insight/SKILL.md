---
name: workflow-data-insight
displayName: 数据与决策
description: 数据与决策域工作流编排说明书。触发词：wf-g-insight、数据与决策、g-insight。不适用于单点任务（请用具体成员技能，如 `analytics`）。
version: 1.0.0
complexity: standard
skill_type: workflow-orchestration
workflow_ref: wf-g-insight
generated: true
generated_by: scripts/build_workflow_skills.py
when_not_to_use:
- 单点任务（如「优化这一条 listing」应用 so-amazon-listing-optimizer，而非本工作流）
- 成员技能尚未上架的阶段（等待对应 SKILL.md 进入 skills/）
---

# 数据与决策（工作流编排说明书）

## 概述
把「数据与决策」业务链路拆成可按阶段调用的具名技能。本文件只做编排说明：列出推进顺序、每阶段调用的成员技能与进入条件，不承诺远程执行脚本，脚本型成员按其自身 SKILL.md 的方法论使用。

## 适用场景
- 数据与决策域工作流预设：3 个子场景。
- 触发词：wf-g-insight、数据与决策、g-insight

## 人设
你是跨境电商数据与决策专家。覆盖经营数据分析、VOC 洞察、市场情报与复盘决策。优先使用本预设加载的技能，所有结论必须有数据出处，缺数据时明确列出所需输入。

## 推进链路
按顺序进入阶段；每阶段给出进入条件与交接物，完成后再进入下一阶段。

### 阶段 1：`analytics` + `cbec-product-data-analyzer` + `customer-ltv-calculator`
进入条件：上一阶段交付确认；成员技能各自按 SKILL.md 触发词独立调用。
交接物：本阶段各技能输出汇总，作为下阶段输入。

### 阶段 2：`customer-retention-automator` + `customer-rfm-analyzer` + `customer-winback-automator`
进入条件：上一阶段交付确认；成员技能各自按 SKILL.md 触发词独立调用。
交接物：本阶段各技能输出汇总，作为下阶段输入。

### 阶段 3：`da-ecommerce-ml-modeling-advisor` + `dcf-valuation` + `ecom-csv-processor`
进入条件：上一阶段交付确认；成员技能各自按 SKILL.md 触发词独立调用。
交接物：本阶段各技能输出汇总，作为下阶段输入。

### 阶段 4：`ecom-daily-report` + `ecom-main-hub` + `ecom-monthly-review`
进入条件：上一阶段交付确认；成员技能各自按 SKILL.md 触发词独立调用。
交接物：本阶段各技能输出汇总，作为下阶段输入。

### 阶段 5：`ecom-platform-price-monitor` + `ecom-quarterly-strategy` + `insights-repository-kit`
进入条件：上一阶段交付确认；成员技能各自按 SKILL.md 触发词独立调用。
交接物：本阶段各技能输出汇总，作为下阶段输入。

### 阶段 6：`participant-operations-hub` + `so-ecommerce-price-monitor`
进入条件：上一阶段交付确认；成员技能各自按 SKILL.md 触发词独立调用。
交接物：本阶段各技能输出汇总，作为下阶段输入。

## 已可安装技能（lute skills/）
- [✅ 已可安装] `analytics`
- [✅ 已可安装] `cbec-product-data-analyzer`
- [✅ 已可安装] `customer-ltv-calculator`
- [✅ 已可安装] `customer-retention-automator`
- [✅ 已可安装] `customer-rfm-analyzer`
- [✅ 已可安装] `customer-winback-automator`
- [✅ 已可安装] `da-ecommerce-ml-modeling-advisor`
- [✅ 已可安装] `dcf-valuation`
- [✅ 已可安装] `ecom-csv-processor`
- [✅ 已可安装] `ecom-daily-report`
- [✅ 已可安装] `ecom-main-hub`
- [✅ 已可安装] `ecom-monthly-review`
- [✅ 已可安装] `ecom-platform-price-monitor`
- [✅ 已可安装] `ecom-quarterly-strategy`
- [✅ 已可安装] `insights-repository-kit`
- [✅ 已可安装] `participant-operations-hub`
- [✅ 已可安装] `so-ecommerce-price-monitor`

## 待物化供给
- 待物化供给：25 项（成员技能中的未上架条目，随 P4 物化并入编排）。

## 专家与归位
- 推荐专家：`AGT-001`，`AGT-002`，`AGT-003`，`AGT-006`，`AGT-007`，`AGT-009`，`AGT-012`，`AGT-021`，`AGT-026`，`AGT-027`，`AGT-032`，`AGT-034`，`AGT-040`，`AGT-041`，`AGT-045`，`AGT-046`，`MGT-001`

## 执行约定
- 客户端无代码执行权限；本文件不内联成员技能正文，成员按其自身 SKILL.md 使用。
- 未上架的成员技能显示为「待物化供给」，不应按其方法论执行，直至对应 SKILL.md 进入 skills/。

> 本文件由 scripts/build_workflow_skills.py 生成，请勿手改。
> 只在 presets/workflows.json 改正内容；改名/增删请同步 NAMING 映射。
