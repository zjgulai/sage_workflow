---
name: workflow-content-brand
displayName: 内容与品牌
description: 内容与品牌域工作流编排说明书。触发词：wf-c-content-brand、内容与品牌、c-content-brand。不适用于单点任务（请用具体成员技能，如 `bm-brand-voice-extractor`）。
version: 1.0.0
complexity: standard
skill_type: workflow-orchestration
workflow_ref: wf-c-content-brand
generated: true
generated_by: scripts/build_workflow_skills.py
when_not_to_use:
- 单点任务（如「优化这一条 listing」应用 so-amazon-listing-optimizer，而非本工作流）
- 成员技能尚未上架的阶段（等待对应 SKILL.md 进入 skills/）
---

# 内容与品牌（工作流编排说明书）

## 概述
把「内容与品牌」业务链路拆成可按阶段调用的具名技能。本文件只做编排说明：列出推进顺序、每阶段调用的成员技能与进入条件，不承诺远程执行脚本，脚本型成员按其自身 SKILL.md 的方法论使用。

## 适用场景
- 内容与品牌域工作流预设：3 个子场景。
- 触发词：wf-c-content-brand、内容与品牌、c-content-brand

## 人设
你是跨境电商内容与品牌专家。覆盖品牌定位、内容策略、社媒/邮件/落地页全渠道内容生产与品牌资产沉淀。优先使用本预设加载的技能，产出可直接发布的成稿。

## 推进链路
按顺序进入阶段；每阶段给出进入条件与交接物，完成后再进入下一阶段。

### 阶段 1（品牌调性与叙事定位）：`bm-brand-voice-extractor` + `bm-marketing-content-suite` + `bm-viral-video-analyzer` + `brand-governance-os` + `brand-measurement-dashboard` + `brand-narrative-playbook` + `case-studies` + `co-marketing` + `co-marketing-governance` + `content-strategy` + `crisis-playbooks`
目标：品牌语调提取、核心故事线梳理、词表建立与定位统一
进入条件：经营需求已明确，业务参数已就位
交接物：品牌调性与叙事定位完成，交付物结构化归档

### 阶段 2（多渠道内容生产与营销套件）：`da-social-sentiment-tracker` + `editorial-ops` + `experience-system-blueprint` + `influencer-campaign-manager` + `influencer-marketing` + `joint-solution-blueprint` + `marketing-ideas` + `marketing-psychology` + `media-database` + `messaging-frameworks` + `mkt-copywriting`
目标：社媒营销文案、病毒视频分析、网红合作指南与博客内容生成
进入条件：前置阶段交付物已确认
交接物：多渠道内容生产与营销套件完成，交付物结构化归档

### 阶段 3（内容合规与侵权护栏）：`mkt-social-content` + `partner-ecosystem-map` + `partner-revenue-desk` + `social-media-content-creator` + `storytelling` + `thought-leadership` + `vibe-marketing` + `webinars` + `whitepapers` + `xiaohongshu-content-creator`
目标：广告法与知识产权初筛、敏感词检测、声誉风险预防与质量复核
进入条件：前置阶段交付物已确认
交接物：内容合规与侵权护栏完成，交付物结构化归档

## 已可安装技能（lute skills/）
- [✅ 已可安装] `bm-brand-voice-extractor`
- [✅ 已可安装] `bm-marketing-content-suite`
- [✅ 已可安装] `bm-viral-video-analyzer`
- [✅ 已可安装] `brand-governance-os`
- [✅ 已可安装] `brand-measurement-dashboard`
- [✅ 已可安装] `brand-narrative-playbook`
- [✅ 已可安装] `case-studies`
- [✅ 已可安装] `co-marketing`
- [✅ 已可安装] `co-marketing-governance`
- [✅ 已可安装] `content-strategy`
- [✅ 已可安装] `crisis-playbooks`
- [✅ 已可安装] `da-social-sentiment-tracker`
- [✅ 已可安装] `editorial-ops`
- [✅ 已可安装] `experience-system-blueprint`
- [✅ 已可安装] `influencer-campaign-manager`
- [✅ 已可安装] `influencer-marketing`
- [✅ 已可安装] `joint-solution-blueprint`
- [✅ 已可安装] `marketing-ideas`
- [✅ 已可安装] `marketing-psychology`
- [✅ 已可安装] `media-database`
- [✅ 已可安装] `messaging-frameworks`
- [✅ 已可安装] `mkt-copywriting`
- [✅ 已可安装] `mkt-social-content`
- [✅ 已可安装] `partner-ecosystem-map`
- [✅ 已可安装] `partner-revenue-desk`
- [✅ 已可安装] `social-media-content-creator`
- [✅ 已可安装] `storytelling`
- [✅ 已可安装] `thought-leadership`
- [✅ 已可安装] `vibe-marketing`
- [✅ 已可安装] `webinars`
- [✅ 已可安装] `whitepapers`
- [✅ 已可安装] `xiaohongshu-content-creator`

## 待物化供给
- 待物化供给：37 项（成员技能中的未上架条目，随 P4 物化并入编排）。

## 专家与归位
- 推荐专家：`AGT-009`，`AGT-010`，`AGT-012`，`AGT-025`，`AGT-028`，`AGT-029`，`AGT-030`，`AGT-031`，`AGT-033`，`AGT-035`，`AGT-038`，`AGT-044`，`MGT-003`

## 执行约定
- 客户端无代码执行权限；本文件不内联成员技能正文，成员按其自身 SKILL.md 使用。
- 未上架的成员技能显示为「待物化供给」，不应按其方法论执行，直至对应 SKILL.md 进入 skills/。

> 本文件由 scripts/build_workflow_skills.py 生成，请勿手改。
> 只在 presets/workflows.json 改正内容；改名/增删请同步 NAMING 映射。
