---
title: ADR-0002 业务场景目录采用五级组织模型（Sanbao 组织层 + xpert 任务层）
doc_type: architecture
module: catalog
topic: org-taxonomy
status: stable
created: 2026-12-06
updated: 2026-12-06
owner: self
source: human+ai
---

# ADR-0002: 业务场景目录采用五级组织模型

## Problem

「业务场景」页的分类维度混乱：

- `skills_structure.csv` 的 `business_domain` 仅 7 值，81 个 skill 中 79% 挤在「跨境电商」，且业务轴与技术轴混用。
- 已上线的 xpert 场景树（零售电商→s2→s3→766 tid）只覆盖任务覆盖地图，不回答「这是什么组织里的什么岗位在什么场景用什么技能」。
- Sanbao 仓已有完整的组织本体（4 平面 53 岗）与技能归位数据（role-assignments 293 技能），xpert 有 766 个带岗位文本的任务答案——三仓数据各自为政，无统一浏览入口。

## Decision

1. 目录模型定为五级递进：**组织 → 业务场景 → 专家 → 任务场景 → 技能**。
   - L1 组织：Sanbao `organization-graph.json` 4 平面 + `management-catalog.json` 3 MGT。
   - L2 业务场景：Sanbao `skill-taxonomy-v2` 8 大场景→28 细分场景（选它而非 SCN-001~020，因 role-assignments 已按此轴完成技能归位）。
   - L3 专家：Sanbao 53 岗（50 AGT + 3 MGT）。
   - L4 任务场景：xpert wave_plan s2×96→s3×455。
   - L5 技能：lute `skills/` 81 个 + xpert 766 个 tid 答案包。
2. **级联筛选而非严格树**：层级间是多对多（专家跨场景、技能可隶属多岗、xpert 场景与 Sanbao 场景不同构），页面做逐级过滤器。
3. 数据一律**快照入仓**（`src/backend/app/data/org_taxonomy.json`），三仓均 private，不运行时拉取；更新走「重跑 `scripts/build_org_taxonomy.py` + commit」。
4. `business_domain` 保留原语义（职能轴），新分类走独立 `scenario`/归位字段，不改生成物 `layout/`。
5. 无归位证据的条目进「未归位」桶，不编造映射（沿用 Sanbao `gap` 纪律）。
6. 实施两步走：第一步数据管道+只读浏览（tid 挂 `对应岗位` 原文）；第二步 M1 名桥接/M2 岗位归位/M3 专家归位升级为 AGT-XXX 级。

追踪：Spec #18；Tickets #19–#22。

## Alternatives considered

- **沿用 Sanbao skill-center 的 8 域扁平映射**：粒度太粗（无细分场景、无专家轴），只解决混轴不解决粒度。
- **用 SCN-001~020 作业务场景层**：与 role 的 `scenarios` 字段直连，但状态是「待访谈验证」且粒度粗；taxonomy-v2 有全量技能归位证据，故选后者。
- **画成严格树**：层级关系实为多对多，强行树形会丢失「一技能多岗」「一岗多场景」的真实拓扑。
- **运行时从 GitHub 拉取 Sanbao/xpert 数据**：三仓均 private，运行时依赖不可行；快照+重跑脚本与 `xpert_scenarios.json` 先例一致。

## Consequences

- catalog 页需新增级联浏览组件；`/api/taxonomy` 加入公开白名单。
- 第二步归位工程量集中在 M2（766 tid 的自由文本岗位 → 53 岗映射），需 LLM 批量初判+人工抽检。
- 三仓任一侧分类更新需手动重跑生成脚本，存在快照漂移风险（可接受，已在 spec 声明）。
