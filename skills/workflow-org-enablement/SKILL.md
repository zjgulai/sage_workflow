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

### 阶段 1（AI 与自动化工具链接入）：`accio-mcp-cli` + `com-knowledge-extractor` + `create-website` + `data-web-scrapy-designer` + `doc-coauthoring` + `file-history-manager` + `gmail-assistant` + `internal-comms` + `kee-anchor-based-text-splitter` + `kee-knowledge-similarity-analyzer` + `kee-mece-knowledge-extractor`
目标：MCP 工具链配置、基础能力登记与知识库结构化抽取
进入条件：经营需求已明确，业务参数已就位
交接物：AI 与自动化工具链接入完成，交付物结构化归档

### 阶段 2（组织协作 SOP 与数字员工赋能）：`kee-semantic-bucketer` + `kee-semantic-density-analyzer` + `kee-semantic-document-chunker` + `kee-taxonomy-normalizer` + `lute-llm-tech-research` + `lute-skills-creator` + `lute-skills-doctor` + `lute-skills-eval` + `lute-skills-manage` + `lute-skills-opt` + `self-improvement`
目标：团队协作工作流下发、数字员工席位装配与提示词标准库维护
进入条件：前置阶段交付物已确认
交接物：组织协作 SOP 与数字员工赋能完成，交付物结构化归档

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
