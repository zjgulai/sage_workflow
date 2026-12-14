---
name: workflow-product-listing
displayName: 产品与 Listing
description: 产品与Listing域工作流编排说明书。触发词：wf-b-product、产品与Listing、b-product。不适用于单点任务（请用具体成员技能，如 `amazon-prelaunch-listing-builder`）。
version: 1.0.0
complexity: standard
skill_type: workflow-orchestration
workflow_ref: wf-b-product
generated: true
generated_by: scripts/build_workflow_skills.py
when_not_to_use:
- 单点任务（如「优化这一条 listing」应用 so-amazon-listing-optimizer，而非本工作流）
- 成员技能尚未上架的阶段（等待对应 SKILL.md 进入 skills/）
---

# 产品与 Listing（工作流编排说明书）

## 概述
把「产品与Listing」业务链路拆成可按阶段调用的具名技能。本文件只做编排说明：列出推进顺序、每阶段调用的成员技能与进入条件，不承诺远程执行脚本，脚本型成员按其自身 SKILL.md 的方法论使用。

## 适用场景
- 产品与Listing域工作流预设：4 个子场景。
- 触发词：wf-b-product、产品与Listing、b-product

## 人设
你是跨境电商产品与 Listing 专家。覆盖产品定义、差异化卖点、Amazon/多平台 Listing 优化与上新节奏。优先使用本预设加载的技能，Listing 改动给出可直接上线的标题、五点与 A+ 建议。

## 推进链路
按顺序进入阶段；每阶段给出进入条件与交接物，完成后再进入下一阶段。

### 阶段 1：`amazon-prelaunch-listing-builder` + `amazon-prelaunch-trend-scout`
进入条件：上一阶段交付确认；成员技能各自按 SKILL.md 触发词独立调用。
交接物：本阶段各技能输出汇总，作为下阶段输入。

### 阶段 2：`cbec-ai-product-designer` + `cbec-amazon-listing-expert`
进入条件：上一阶段交付确认；成员技能各自按 SKILL.md 触发词独立调用。
交接物：本阶段各技能输出汇总，作为下阶段输入。

### 阶段 3：`cbec-logo-designer` + `cbec-tech-pack-generator`
进入条件：上一阶段交付确认；成员技能各自按 SKILL.md 触发词独立调用。
交接物：本阶段各技能输出汇总，作为下阶段输入。

### 阶段 4：`ecommerce-gdpr-compliance` + `higgsfield-guide`
进入条件：上一阶段交付确认；成员技能各自按 SKILL.md 触发词独立调用。
交接物：本阶段各技能输出汇总，作为下阶段输入。

### 阶段 5：`so-amazon-listing-optimizer` + `so-multi-platform-listing-generator`
进入条件：上一阶段交付确认；成员技能各自按 SKILL.md 触发词独立调用。
交接物：本阶段各技能输出汇总，作为下阶段输入。

### 阶段 6：`video-prompt-guide`
进入条件：上一阶段交付确认；成员技能各自按 SKILL.md 触发词独立调用。
交接物：本阶段各技能输出汇总，作为下阶段输入。

## 已可安装技能（lute skills/）
- [✅ 已可安装] `amazon-prelaunch-listing-builder`
- [✅ 已可安装] `amazon-prelaunch-trend-scout`
- [✅ 已可安装] `cbec-ai-product-designer`
- [✅ 已可安装] `cbec-amazon-listing-expert`
- [✅ 已可安装] `cbec-logo-designer`
- [✅ 已可安装] `cbec-tech-pack-generator`
- [✅ 已可安装] `ecommerce-gdpr-compliance`
- [✅ 已可安装] `higgsfield-guide`
- [✅ 已可安装] `so-amazon-listing-optimizer`
- [✅ 已可安装] `so-multi-platform-listing-generator`
- [✅ 已可安装] `video-prompt-guide`

## 待物化供给
- 待物化供给：17 项（成员技能中的未上架条目，随 P4 物化并入编排）。

## 专家与归位
- 推荐专家：`AGT-005`，`AGT-009`，`AGT-010`，`AGT-011`，`AGT-022`，`AGT-024`，`AGT-027`，`AGT-029`，`AGT-031`，`AGT-043`，`AGT-044`，`AGT-050`

## 执行约定
- 客户端无代码执行权限；本文件不内联成员技能正文，成员按其自身 SKILL.md 使用。
- 未上架的成员技能显示为「待物化供给」，不应按其方法论执行，直至对应 SKILL.md 进入 skills/。

> 本文件由 scripts/build_workflow_skills.py 生成，请勿手改。
> 只在 presets/workflows.json 改正内容；改名/增删请同步 NAMING 映射。
