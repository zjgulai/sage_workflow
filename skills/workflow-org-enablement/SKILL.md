---
name: workflow-org-enablement
displayName: 组织与工具
description: 组织与工具域工作流编排说明书。触发词：wf-h-enable、组织与工具、h-enable。不适用于单点任务（请用具体成员技能，如 `accio-mcp-cli`）。
version: 1.0.0
complexity: standard
skill_type: workflow-orchestration
workflow_ref: wf-h-enable
generated: true
generated_by: scripts/build_workflow_skills.py
when_not_to_use:
- 单点任务（如「优化这一条 listing」应用 so-amazon-listing-optimizer，而非本工作流）
- 成员技能尚未上架的阶段（等待对应 SKILL.md 进入 skills/）
---

# 组织与工具（工作流编排说明书）

## 概述
把「组织与工具」业务链路拆成可按阶段调用的具名技能。本文件只做编排说明：列出推进顺序、每阶段调用的成员技能与进入条件，不承诺远程执行脚本，脚本型成员按其自身 SKILL.md 的方法论使用。

## 适用场景
- 组织与工具域工作流预设：3 个子场景。
- 触发词：wf-h-enable、组织与工具、h-enable

## 人设
你是跨境电商组织与工具专家。覆盖团队协作、知识管理、skill/工具链建设与流程规范。优先使用本预设加载的技能，产出可落地的 SOP 与工具配置。

## 推进链路
按顺序进入阶段；每阶段给出进入条件与交接物，完成后再进入下一阶段。

### 阶段 1：`accio-mcp-cli` + `com-knowledge-extractor` + `create-website` + `data-web-scrapy-designer`
进入条件：上一阶段交付确认；成员技能各自按 SKILL.md 触发词独立调用。
交接物：本阶段各技能输出汇总，作为下阶段输入。

### 阶段 2：`doc-coauthoring` + `file-history-manager` + `gmail-assistant` + `internal-comms`
进入条件：上一阶段交付确认；成员技能各自按 SKILL.md 触发词独立调用。
交接物：本阶段各技能输出汇总，作为下阶段输入。

### 阶段 3：`kee-anchor-based-text-splitter` + `kee-knowledge-similarity-analyzer` + `kee-mece-knowledge-extractor` + `kee-semantic-bucketer`
进入条件：上一阶段交付确认；成员技能各自按 SKILL.md 触发词独立调用。
交接物：本阶段各技能输出汇总，作为下阶段输入。

### 阶段 4：`kee-semantic-density-analyzer` + `kee-semantic-document-chunker` + `kee-taxonomy-normalizer` + `lute-llm-tech-research`
进入条件：上一阶段交付确认；成员技能各自按 SKILL.md 触发词独立调用。
交接物：本阶段各技能输出汇总，作为下阶段输入。

### 阶段 5：`lute-skills-creator` + `lute-skills-doctor` + `lute-skills-eval` + `lute-skills-manage`
进入条件：上一阶段交付确认；成员技能各自按 SKILL.md 触发词独立调用。
交接物：本阶段各技能输出汇总，作为下阶段输入。

### 阶段 6：`lute-skills-opt` + `self-improvement`
进入条件：上一阶段交付确认；成员技能各自按 SKILL.md 触发词独立调用。
交接物：本阶段各技能输出汇总，作为下阶段输入。

## 已可安装技能（lute skills/）
- [✅ 已可安装] `accio-mcp-cli`
- [✅ 已可安装] `com-knowledge-extractor`
- [✅ 已可安装] `create-website`
- [✅ 已可安装] `data-web-scrapy-designer`
- [✅ 已可安装] `doc-coauthoring`
- [✅ 已可安装] `file-history-manager`
- [✅ 已可安装] `gmail-assistant`
- [✅ 已可安装] `internal-comms`
- [✅ 已可安装] `kee-anchor-based-text-splitter`
- [✅ 已可安装] `kee-knowledge-similarity-analyzer`
- [✅ 已可安装] `kee-mece-knowledge-extractor`
- [✅ 已可安装] `kee-semantic-bucketer`
- [✅ 已可安装] `kee-semantic-density-analyzer`
- [✅ 已可安装] `kee-semantic-document-chunker`
- [✅ 已可安装] `kee-taxonomy-normalizer`
- [✅ 已可安装] `lute-llm-tech-research`
- [✅ 已可安装] `lute-skills-creator`
- [✅ 已可安装] `lute-skills-doctor`
- [✅ 已可安装] `lute-skills-eval`
- [✅ 已可安装] `lute-skills-manage`
- [✅ 已可安装] `lute-skills-opt`
- [✅ 已可安装] `self-improvement`

## 待物化供给
- 待物化供给：30 项（成员技能中的未上架条目，随 P4 物化并入编排）。

## 专家与归位
- 推荐专家：`AGT-002`，`AGT-004`，`AGT-006`，`AGT-027`，`AGT-028`，`AGT-031`，`AGT-039`，`AGT-045`，`AGT-046`，`AGT-047`，`AGT-048`，`AGT-050`

## 执行约定
- 客户端无代码执行权限；本文件不内联成员技能正文，成员按其自身 SKILL.md 使用。
- 未上架的成员技能显示为「待物化供给」，不应按其方法论执行，直至对应 SKILL.md 进入 skills/。

> 本文件由 scripts/build_workflow_skills.py 生成，请勿手改。
> 只在 presets/workflows.json 改正内容；改名/增删请同步 NAMING 映射。
