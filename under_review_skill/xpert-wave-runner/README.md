# xpert-wave-runner

Xpert 标注项目答案资产包批量生产的波次编排器（`v1.1.0`，流水线型 skill，L2 真实任务验证级）。

## 来源与演进

蒸馏自 xpert 项目 `wave_00~98`（775 道 `wave_plan` 题 / 全仓 1,179 题资产）真实生产，并于 `v1.1.0` 回流 2026-12-17 六题结构性返修门禁与 Wave W0 离线清障规范。

- 波次坑位源：`xpert/docs/retro/2026-12-04-wave-runner-retro.md`
- 返修防复发源：`xpert/docs/retro/2026-12-17-six-rework-retro.md`
- 前置质量门禁：`xpert/answers/_shared/TASK_QUALITY_GATE.md`（G1 泄漏防火墙 / G2 专家判断张力 / G3 口径先行与证据主权）
- 生命周期规范：本仓 `docs/workflows/skill-lifecycle-workflow.md`（ADR-0001）

## 参数

| 参数 | 说明 |
|---|---|
| xpert 仓根 | 默认仓内 `xpert/`；已随仓内 xpert/ 快照解析 |
| wave_plan | `batches/wave_plan.json`，状态机 ready/generating/pending |
| 状态文件 | `tmp/wave_runner_state.md`（agent 映射/计数/事故史，唯一可靠断点） |
| W0 辅助脚本 | `xpert/scripts/backfill_p2_meta.py`（P2 领题回填）、`xpert/scripts/inject_xlsx_formula_cache.py`（OOXML 公式缓存注入） |
| 品牌/红线 | `references/business-context.md`（私有上下文与公仓脱敏铁律） |
| 坑位全集 | `references/pitfalls.md` + 两份 xpert retro 原文 |

## 使用

触发后按 SKILL.md §0 断点恢复 → §1 G1~G3 前置门禁与流水线契约 → §2 ability/P2 判定 → §3 每波 SOP 连跑。QA 口径：P1 `0 FAIL/0 WARN`，P2 离线占位（`spec-pending [0/0]`）恰 `0 FAIL/2 WARN`（领题回填后转 `0 FAIL/0 WARN`）。

## 晋升条件（under_review → skills/）

- [ ] ≥1 个真实 wave 任务端到端跑通（L2 验收）
- [ ] 路径参数化验证：在非默认仓根路径下 SOP 仍可执行
- [ ] `validate-skill.py --strict` 0 warning
- [ ] `lute-skills-eval` score ≥ 85

## 退役条件

- xpert 批量生产项目结束且无后续波次 → 归档 `archive/` 或迁回 xpert 项目 `.devin/skills/`
