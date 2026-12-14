---
name: workflow-traffic-acquisition
displayName: 流量与获客
description: 流量与获客域工作流编排说明书。触发词：wf-d-traffic、流量与获客、d-traffic。不适用于单点任务（请用具体成员技能，如 `ab-test-setup`）。
version: 1.0.0
complexity: standard
skill_type: workflow-orchestration
workflow_ref: wf-d-traffic
generated: true
generated_by: scripts/build_workflow_skills.py
when_not_to_use:
- 单点任务（如「优化这一条 listing」应用 so-amazon-listing-optimizer，而非本工作流）
- 成员技能尚未上架的阶段（等待对应 SKILL.md 进入 skills/）
---

# 流量与获客（工作流编排说明书）

## 概述
把「流量与获客」业务链路拆成可按阶段调用的具名技能。本文件只做编排说明：列出推进顺序、每阶段调用的成员技能与进入条件，不承诺远程执行脚本，脚本型成员按其自身 SKILL.md 的方法论使用。

## 适用场景
- 流量与获客域工作流预设：3 个子场景。
- 触发词：wf-d-traffic、流量与获客、d-traffic

## 人设
你是跨境电商流量与获客专家。覆盖 SEO/GEO、付费广告、社媒分发与红人合作的流量获取打法。优先使用本预设加载的技能，方案给出可执行的渠道组合与预算分配逻辑。

## 推进链路
按顺序进入阶段；每阶段给出进入条件与交接物，完成后再进入下一阶段。

### 阶段 1：`ab-test-setup` + `amazon-prelaunch-ad-budget` + `attribution` + `cbec-etsy-seo-optimizer`
进入条件：上一阶段交付确认；成员技能各自按 SKILL.md 触发词独立调用。
交接物：本阶段各技能输出汇总，作为下阶段输入。

### 阶段 2：`google-shopping-feed-optimizer` + `gtm-outreach-automation` + `lifecycle-marketing-automator` + `marketing-roas-analyzer`
进入条件：上一阶段交付确认；成员技能各自按 SKILL.md 触发词独立调用。
交接物：本阶段各技能输出汇总，作为下阶段输入。

### 阶段 3：`mkt-ad-creative` + `mkt-cold-email` + `mkt-email-sequence` + `mkt-paid-ads`
进入条件：上一阶段交付确认；成员技能各自按 SKILL.md 触发词独立调用。
交接物：本阶段各技能输出汇总，作为下阶段输入。

### 阶段 4：`programmatic-seo-strategist` + `seo-competitor-analyzer` + `seo-content-optimizer` + `seo-geo-optimizer`
进入条件：上一阶段交付确认；成员技能各自按 SKILL.md 触发词独立调用。
交接物：本阶段各技能输出汇总，作为下阶段输入。

### 阶段 5：`seo-keyword-research` + `seo-main-hub` + `seo-multilingual` + `seo-technical-audit`
进入条件：上一阶段交付确认；成员技能各自按 SKILL.md 触发词独立调用。
交接物：本阶段各技能输出汇总，作为下阶段输入。

### 阶段 6：`seo-writing` + `serp-ranking-analyzer` + `so-amazon-ppc-analyzer` + `tiktok-ads-strategy`
进入条件：上一阶段交付确认；成员技能各自按 SKILL.md 触发词独立调用。
交接物：本阶段各技能输出汇总，作为下阶段输入。

## 已可安装技能（lute skills/）
- [✅ 已可安装] `ab-test-setup`
- [✅ 已可安装] `amazon-prelaunch-ad-budget`
- [✅ 已可安装] `attribution`
- [✅ 已可安装] `cbec-etsy-seo-optimizer`
- [✅ 已可安装] `google-shopping-feed-optimizer`
- [✅ 已可安装] `gtm-outreach-automation`
- [✅ 已可安装] `lifecycle-marketing-automator`
- [✅ 已可安装] `marketing-roas-analyzer`
- [✅ 已可安装] `mkt-ad-creative`
- [✅ 已可安装] `mkt-cold-email`
- [✅ 已可安装] `mkt-email-sequence`
- [✅ 已可安装] `mkt-paid-ads`
- [✅ 已可安装] `programmatic-seo-strategist`
- [✅ 已可安装] `seo-competitor-analyzer`
- [✅ 已可安装] `seo-content-optimizer`
- [✅ 已可安装] `seo-geo-optimizer`
- [✅ 已可安装] `seo-keyword-research`
- [✅ 已可安装] `seo-main-hub`
- [✅ 已可安装] `seo-multilingual`
- [✅ 已可安装] `seo-technical-audit`
- [✅ 已可安装] `seo-writing`
- [✅ 已可安装] `serp-ranking-analyzer`
- [✅ 已可安装] `so-amazon-ppc-analyzer`
- [✅ 已可安装] `tiktok-ads-strategy`

## 待物化供给
- 待物化供给：24 项（成员技能中的未上架条目，随 P4 物化并入编排）。

## 专家与归位
- 推荐专家：`AGT-003`，`AGT-007`，`AGT-008`，`AGT-021`，`AGT-022`，`AGT-025`，`AGT-027`，`AGT-028`，`AGT-030`，`AGT-032`，`AGT-033`，`AGT-034`，`AGT-035`，`AGT-038`，`AGT-041`

## 执行约定
- 客户端无代码执行权限；本文件不内联成员技能正文，成员按其自身 SKILL.md 使用。
- 未上架的成员技能显示为「待物化供给」，不应按其方法论执行，直至对应 SKILL.md 进入 skills/。

> 本文件由 scripts/build_workflow_skills.py 生成，请勿手改。
> 只在 presets/workflows.json 改正内容；改名/增删请同步 NAMING 映射。
