---
name: workflow-sales-conversion
displayName: 销售与转化
description: 销售与转化域工作流编排说明书。触发词：wf-e-sales、销售与转化、e-sales。不适用于单点任务（请用具体成员技能，如 `b2b-payment-terms-optimizer`）。
version: 1.0.0
complexity: standard
skill_type: workflow-orchestration
workflow_ref: wf-e-sales
generated: true
generated_by: scripts/build_workflow_skills.py
when_not_to_use:
- 单点任务（如「优化这一条 listing」应用 so-amazon-listing-optimizer，而非本工作流）
- 成员技能尚未上架的阶段（等待对应 SKILL.md 进入 skills/）
---

# 销售与转化（工作流编排说明书）

## 概述
把「销售与转化」业务链路拆成可按阶段调用的具名技能。本文件只做编排说明：列出推进顺序、每阶段调用的成员技能与进入条件，不承诺远程执行脚本，脚本型成员按其自身 SKILL.md 的方法论使用。

## 适用场景
- 销售与转化域工作流预设：4 个子场景。
- 触发词：wf-e-sales、销售与转化、e-sales

## 人设
你是跨境电商销售与转化专家。覆盖客户沟通、促销策略、转化漏斗优化与销售话术。优先使用本预设加载的技能，输出可直接使用的触达话术与转化实验清单。

## 推进链路
按顺序进入阶段；每阶段给出进入条件与交接物，完成后再进入下一阶段。

### 阶段 1：`b2b-payment-terms-optimizer` + `buy-now-pay-later-setup` + `campaign-planning` + `cart-abandonment-recovery` + `channel-integration`
进入条件：上一阶段交付确认；成员技能各自按 SKILL.md 触发词独立调用。
交接物：本阶段各技能输出汇总，作为下阶段输入。

### 阶段 2：`chargeback-dispute-manager` + `checkout-flow-optimizer` + `coupon-discount-manager` + `discount-promotion-engine` + `dynamic-pricing-engine`
进入条件：上一阶段交付确认；成员技能各自按 SKILL.md 触发词独立调用。
交接物：本阶段各技能输出汇总，作为下阶段输入。

### 阶段 3：`ecom-promo-analysis` + `freemium-upgrade-optimizer` + `helpdesk-order-integration` + `invoice-generator` + `loyalty-points-designer`
进入条件：上一阶段交付确认；成员技能各自按 SKILL.md 触发词独立调用。
交接物：本阶段各技能输出汇总，作为下阶段输入。

### 阶段 4：`mkt-cro-optimization` + `mkt-launch-strategy` + `mkt-main-hub` + `multi-currency-checkout` + `payment-fraud-detector`
进入条件：上一阶段交付确认；成员技能各自按 SKILL.md 触发词独立调用。
交接物：本阶段各技能输出汇总，作为下阶段输入。

### 阶段 5：`product-launch-planner` + `product-marketing-brief` + `product-marketing-context` + `referral-program-builder` + `review-request-automator`
进入条件：上一阶段交付确认；成员技能各自按 SKILL.md 触发词独立调用。
交接物：本阶段各技能输出汇总，作为下阶段输入。

### 阶段 6：`seasonal-campaign-automator` + `social-commerce-sync` + `tiktok-shop-setup`
进入条件：上一阶段交付确认；成员技能各自按 SKILL.md 触发词独立调用。
交接物：本阶段各技能输出汇总，作为下阶段输入。

## 已可安装技能（lute skills/）
- [✅ 已可安装] `b2b-payment-terms-optimizer`
- [✅ 已可安装] `buy-now-pay-later-setup`
- [✅ 已可安装] `campaign-planning`
- [✅ 已可安装] `cart-abandonment-recovery`
- [✅ 已可安装] `channel-integration`
- [✅ 已可安装] `chargeback-dispute-manager`
- [✅ 已可安装] `checkout-flow-optimizer`
- [✅ 已可安装] `coupon-discount-manager`
- [✅ 已可安装] `discount-promotion-engine`
- [✅ 已可安装] `dynamic-pricing-engine`
- [✅ 已可安装] `ecom-promo-analysis`
- [✅ 已可安装] `freemium-upgrade-optimizer`
- [✅ 已可安装] `helpdesk-order-integration`
- [✅ 已可安装] `invoice-generator`
- [✅ 已可安装] `loyalty-points-designer`
- [✅ 已可安装] `mkt-cro-optimization`
- [✅ 已可安装] `mkt-launch-strategy`
- [✅ 已可安装] `mkt-main-hub`
- [✅ 已可安装] `multi-currency-checkout`
- [✅ 已可安装] `payment-fraud-detector`
- [✅ 已可安装] `product-launch-planner`
- [✅ 已可安装] `product-marketing-brief`
- [✅ 已可安装] `product-marketing-context`
- [✅ 已可安装] `referral-program-builder`
- [✅ 已可安装] `review-request-automator`
- [✅ 已可安装] `seasonal-campaign-automator`
- [✅ 已可安装] `social-commerce-sync`
- [✅ 已可安装] `tiktok-shop-setup`

## 待物化供给
- 待物化供给：30 项（成员技能中的未上架条目，随 P4 物化并入编排）。

## 专家与归位
- 推荐专家：`AGT-008`，`AGT-010`，`AGT-023`，`AGT-024`，`AGT-025`，`AGT-026`，`AGT-028`，`AGT-029`，`AGT-030`，`AGT-032`，`AGT-033`，`AGT-035`，`AGT-036`，`AGT-037`，`AGT-039`，`AGT-040`，`AGT-042`，`AGT-043`，`AGT-050`，`MGT-002`

## 执行约定
- 客户端无代码执行权限；本文件不内联成员技能正文，成员按其自身 SKILL.md 使用。
- 未上架的成员技能显示为「待物化供给」，不应按其方法论执行，直至对应 SKILL.md 进入 skills/。

> 本文件由 scripts/build_workflow_skills.py 生成，请勿手改。
> 只在 presets/workflows.json 改正内容；改名/增删请同步 NAMING 映射。
