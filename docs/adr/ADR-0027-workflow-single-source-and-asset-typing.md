---
title: ADR-0027 工作流单一真源裁决、语义分阶段建模与资产分型治理
doc_type: architecture
module: lifecycle
topic: workflow-single-source-and-asset-typing
status: stable
created: 2026-12-20
updated: 2026-12-20
owner: self
source: human+ai
---

# ADR-0027: 工作流单一真源裁决、语义分阶段建模与资产分型治理

> 编号说明：紧接 `ADR-0026`（Sanbao 输送平台双轨策略）。本决策落实适配方案中对工作流真源冲突（C1/C2）的裁决（D-P2）与 WP-08/WP-09 落地标准。

## Context

在 `ADR-0026` Track A 落地后，本仓虽然产出了 8 份 `skills/workflow-*` 编排说明书并并入 catalog（251→259），但在面向 Sage-Native-soul 的深度分析中暴露了结构性问题：

1. **四套工作流表示互不校验**：`presets/workflows.json`（静态归组，无 steps 键）、`skills/workflow-*`（机械按 `N//5` 切分的生成说明书）、`src/backend/app/services/routing.py`（硬编码 4 条链路）、`layout/graph-testing/graph-route-map.csv`（单图 17 行测试路由），四者命名空间互异、互不推导。
2. **缺乏有序步骤语义**：灵魂仓接入标准（D-12 E89 / HR-16）明确规定工作流必须具备结构化阶段与交接契约；原 `workflows.json` 只有平铺的 `member_skills` 数组，无法指导确定性任务交接。
3. **定位混淆风险**：若将本仓 8 份编排技能直接对外声称为「可执行工作流」，会直接违背 ADR-0026「客户端无代码执行权限、降维送达」的基本约束，在对端也因缺乏可执行运行时而被拒收。

## Decision

确立工作流单一真源与资产分型三项硬规则：

### 1. 单一事实源升级（preset-workflows.v2）

- `presets/workflows.json` 正式升级为 `$schema: preset-workflows.v2`，确立为全仓工作流语义的**唯一权威真源（SoT）**。
- 8 个场景家族（`wf-a-market`..`wf-h-enable`）显式补齐 `stages[]` 结构：
  - `stageId` / `stageName`：业务语义明确的阶段标识与名称。
  - `targetSkills`：该阶段调用的有序成员技能列表（步骤闭环）。
  - `enterConditions` / `handoffConditions`：显式声明阶段进入前提与交付产物要求。
  - `timeoutPolicy` / `stopCondition`：声明阶段超时与停止条件。
- 严禁任何子模块独立维护平行工作流配置。`routing.py` 与图路由测试数据降维为内部路由模板/测试夹具，不代表工作流真源。

### 2. 资产分型与供给态锁定（workflow-as-document）

- 8 条工作流家族统一声明 `internal_only: true`。
- 在 `layout/capability_supply_map.csv` 中，8 条工作流统一登记为：
  - `asset_kind: workflow`
  - `declared_supply_state: document_only`
  - `runtime_gate_state: not_runnable`
  - `store_registry_state: not_registered`
  - `explicit_gap_reason: workflow_as_document_no_executable_steps`
- 明确重申：**本仓不承担工作流执行引擎职责**（运行真源归属 Store/桌面控制面），本期绝不推翻 `ADR-0026`。

### 3. 生成与校验守门

- `scripts/build_workflow_skills.py` 改造为严格消费 `stages[]` 语义渲染说明书正文，彻底废除旧版按 `N//5` 机械分块逻辑。
- 新建 `layout/scripts/validate_workflow_single_source.py` 并作为无条件检查挂载至 `scripts/gate.py`，保证：
  1. 所有工作流阶段引用的成员技能 100% 存在于正式技能目录与 Registry 中。
  2. 供给台账中的工作流状态严格对齐 `document_only` 与 `not_registered`。
  3. 任何外部试图私自将未经验收的工作流点亮为 `runnable` 的改动在门禁层 fail-closed 拦截。

## Consequences

- 彻底消除了「四套工作流表示互不校验」的架构债，所有阶段步骤可精确追踪到具名技能。
- 保证了在 Wave 1/2 期间，对外供给状态严格锁定在不产生误导的 `document_only` / `not_registered`，不向对端传递假阳性执行承诺。
- 当未来需要支持端到端自动化可执行工作流时，可在此 `stages[]` 语义基础上以独立工作包扩展适配器，而无需推翻现有架构。
