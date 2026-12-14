---
name: workflow-fulfillment-service
displayName: 履约与售后
description: 履约与售后域工作流编排说明书。触发词：wf-f-fulfillment、履约与售后、f-fulfillment。不适用于单点任务（请用具体成员技能，如 `multi-location-order-router`）。
version: 1.0.0
complexity: standard
skill_type: workflow-orchestration
workflow_ref: wf-f-fulfillment
generated: true
generated_by: scripts/build_workflow_skills.py
when_not_to_use:
- 单点任务（如「优化这一条 listing」应用 so-amazon-listing-optimizer，而非本工作流）
- 成员技能尚未上架的阶段（等待对应 SKILL.md 进入 skills/）
---

# 履约与售后（工作流编排说明书）

## 概述
把「履约与售后」业务链路拆成可按阶段调用的具名技能。本文件只做编排说明：列出推进顺序、每阶段调用的成员技能与进入条件，不承诺远程执行脚本，脚本型成员按其自身 SKILL.md 的方法论使用。

## 适用场景
- 履约与售后域工作流预设：3 个子场景。
- 触发词：wf-f-fulfillment、履约与售后、f-fulfillment

## 人设
你是跨境电商履约与售后专家。覆盖物流方案、库存预测、供应商管理与售后问题处理。优先使用本预设加载的技能，涉及成本与时效的结论必须给出测算依据。

## 推进链路
按顺序进入阶段；每阶段给出进入条件与交接物，完成后再进入下一阶段。

### 阶段 1：`multi-location-order-router` + `multichannel-inventory-sync`
进入条件：上一阶段交付确认；成员技能各自按 SKILL.md 触发词独立调用。
交接物：本阶段各技能输出汇总，作为下阶段输入。

### 阶段 2：`return-policy-designer` + `returns-exchange-automator`
进入条件：上一阶段交付确认；成员技能各自按 SKILL.md 触发词独立调用。
交接物：本阶段各技能输出汇总，作为下阶段输入。

### 阶段 3：`sales-tax-vat-automator` + `scm-inventory-forecaster`
进入条件：上一阶段交付确认；成员技能各自按 SKILL.md 触发词独立调用。
交接物：本阶段各技能输出汇总，作为下阶段输入。

### 阶段 4：`scm-logistics-optimizer` + `scm-main-hub`
进入条件：上一阶段交付确认；成员技能各自按 SKILL.md 触发词独立调用。
交接物：本阶段各技能输出汇总，作为下阶段输入。

### 阶段 5：`tariff-search` + `warehouse-fulfillment-workflow`
进入条件：上一阶段交付确认；成员技能各自按 SKILL.md 触发词独立调用。
交接物：本阶段各技能输出汇总，作为下阶段输入。

## 已可安装技能（lute skills/）
- [✅ 已可安装] `multi-location-order-router`
- [✅ 已可安装] `multichannel-inventory-sync`
- [✅ 已可安装] `return-policy-designer`
- [✅ 已可安装] `returns-exchange-automator`
- [✅ 已可安装] `sales-tax-vat-automator`
- [✅ 已可安装] `scm-inventory-forecaster`
- [✅ 已可安装] `scm-logistics-optimizer`
- [✅ 已可安装] `scm-main-hub`
- [✅ 已可安装] `tariff-search`
- [✅ 已可安装] `warehouse-fulfillment-workflow`

## 待物化供给
- 待物化供给：12 项（成员技能中的未上架条目，随 P4 物化并入编排）。

## 专家与归位
- 推荐专家：`AGT-015`，`AGT-016`，`AGT-017`，`AGT-019`，`AGT-020`，`AGT-037`，`AGT-042`，`AGT-045`

## 执行约定
- 客户端无代码执行权限；本文件不内联成员技能正文，成员按其自身 SKILL.md 使用。
- 未上架的成员技能显示为「待物化供给」，不应按其方法论执行，直至对应 SKILL.md 进入 skills/。

> 本文件由 scripts/build_workflow_skills.py 生成，请勿手改。
> 只在 presets/workflows.json 改正内容；改名/增删请同步 NAMING 映射。
