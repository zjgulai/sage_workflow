---
title: ADR-0001 Skill 生命周期方法论以补充层并入工作台
doc_type: architecture
module: repository-governance
topic: skill-lifecycle-workbench
status: stable
created: 2026-12-05
updated: 2026-12-05
owner: self
source: human+ai
---

# ADR-0001: Skill 生命周期方法论以补充层并入工作台

## Problem

Skill 的创建、评估、迭代流程在工具链中不统一：

- 本仓已有 Universal Skill Schema、lute-skills-creator/eval/opt 执行器与 Iron Law 流程，但方法论主要覆盖「工具型 skill」的可机判评估。
- xpert 项目 42 波真实生产沉淀的「生产 → 复盘 → 蒸馏」路线（`xpert/docs/retro/2026-12-04-wave-runner-retro.md`）验证有效，但未沉淀为可复用规范。
- 本机 `~/.claude/skills`（347）、`~/.agents/skills`（131）等目录中数十个自创 skill 无盘点、无收编路径。
- 缺少把规范变成可执行流程的 meta-skill（流程守门员）。

## Decision

以本仓为 skill 全生命周期管理工作台，落地以下决策：

1. 新建 `docs/workflows/skill-lifecycle-workflow.md` 作为生命周期工作流主文档，覆盖状态机、SKILL.md 模板两层规范、L1/L2/L3 分级评估、两段式迭代、上线 checklist。
2. xpert 方法论作为**补充层**并入：与 `docs/universal-skill-schema.md` 并存引用，不修改其主体；补充「项目型/流水线型 skill」的评估与迭代路径。
3. 分级评估按「可机判性 × 复用频率 × 环境依赖」三轴判定：L1 客观 eval（复用 lute-skills-eval 基建）、L2 真实任务验证、L3 轻量人工。
4. 迭代两段式：上线前 eval-opt 循环 + 上线后坑点 retro 回流（retro 是常态输入，skill 是活文档）。
5. 新建 `under_review_skill/skill-forge/`（流程守门员 meta-skill）与 `under_review_skill/xpert-wave-runner/`（迁移孵化案例），均保持孵化态，晋升需 ≥1 真实任务试跑。
6. 产出两层盘点报告 `docs/reviews/skill-inventory-20261205.md`：仓内存量健康度 + 外部自创 skill 收编候选。
7. xpert 侧仅回写指针到其 retro 文档，不新建文件；`~/ai-now` 不承载文档（其角色是部署目标）。

追踪：Spec #11；Tickets #12–#17。

## Alternatives considered

- **新建独立仓承载工作流**：被否决。本仓已具备 schema、执行器、前后端与部署能力，是唯一名副其实的生命周期工作台；新仓只会制造第二个事实源。
- **修改 universal-skill-schema.md 主体吸收 xpert 方法论**：被否决。现有规范覆盖工具型 skill 且已被 81 个 skill 依赖，推翻风险大；补充层文档足以承载增量方法论，待验证后再考虑合并。
- **仅落文档、不孵化 skill-forge / xpert-wave-runner**：被否决。规范需要可执行载体才闭环；两个孵化 skill 本身就是新流程的第一次 dogfood 验证。
- **以 ~/ai-now 为文档宿主**：被否决。ai-now 是 skill 资产库存与激活层（非 git 仓），不是文档宿主；文档归仓内 docs/。

## Consequences

- 正面：生命周期方法论单一事实源落仓；项目型 skill 有了正式收编路径；skill-forge 使流程可被 agent 执行；盘点报告暴露存量债务。
- 代价：两个 under_review skill 需真实任务试跑才能晋升，短期内 catalog 数量不变；盘点报告是快照，会随 skill 增删过时，需定期刷新；xpert 仓出现跨仓指针，维护时需双仓同步。
- 后续：盘点报告中的收编候选队列另立项分批迁移；skill-forge 晋升评估在首次真实使用后进行。
