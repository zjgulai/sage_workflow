# xpert-wave-runner

Xpert 标注项目答案资产包批量生产的波次编排器（流水线型 skill，L2 真实任务验证级）。

## 来源

蒸馏自 xpert 项目 wave_55~96 共 42 波、766 题真实生产。权威坑位源：`/Users/pray/project/xpert/docs/retro/2026-12-04-wave-runner-retro.md`（跨仓引用）。生命周期规范：本仓 `docs/workflows/skill-lifecycle-workflow.md`（ADR-0001）。

## 参数

| 参数 | 说明 |
|---|---|
| xpert 仓根 | 默认 `~/project/xpert`；迁移/clone 后替换为实际路径 |
| wave_plan | `batches/wave_plan.json`，状态机 ready/generating/pending |
| 状态文件 | `tmp/wave_runner_state.md`（agent 映射/计数/事故史，唯一可靠断点） |
| 品牌/红线 | `references/business-context.md`（私有上下文） |
| 坑位全集 | `references/pitfalls.md` + xpert retro 原文 |

## 使用

触发后按 SKILL.md §0 断点恢复 → §3 每波 SOP 连跑。QA 口径：P1 `0 FAIL/0 WARN`，P2 恰 `0 FAIL/2 WARN`。

## 晋升条件（under_review → skills/）

- [ ] ≥1 个真实 wave 任务端到端跑通（L2 验收）
- [ ] 路径参数化验证：在非默认仓根路径下 SOP 仍可执行
- [ ] `validate-skill.py --strict` 0 warning
- [ ] `lute-skills-eval` score ≥ 85

## 退役条件

- xpert 批量生产项目结束且无后续波次 → 归档 `archive/` 或迁回 xpert 项目 `.devin/skills/`
