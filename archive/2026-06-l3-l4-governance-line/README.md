---
title: 2026-06 L3/L4 治理线归档说明
doc_type: other
module: repository-governance
topic: l3-l4-governance-line-archive
status: archived
created: 2026-11-04
updated: 2026-11-04
owner: self
source: human+ai
---

# 2026-06 L3/L4 治理线归档

## 这是什么

远端 `origin/main` 在 2026-06 由 Codex 会话产出的治理试验线（PR #1–#7）的**全部独有文件**，
于 2026-11-04 分叉合流后从历史提交 05b068d 逐字取出并归档于此。

该线内容：L3 只读证据包采集与校验、L4 授权边界、历史 Skill 命名迁移、逐 Skill momcozy 案例夹具与回归测试。

## 为什么归档而不是并入活跃路径

- 该线为**被取代的平行原型**：其治理目标（证据包、授权边界、命名治理）已由当前仓库的
  `docs/architecture/skill-graph-s0-s6-assessment.md`、`layout/scripts/` 评估套件与 VOC 授权 packet 体系承接。
- 仓库治理规则禁止平行重复版本进入活跃路径（`docs/repo-layout.md`）。
- 保留于此作为历史溯源与参考材料，**不参与任何门禁、CI 与运行时**。

## 内容清单（226 个文件，保留原仓库相对路径）

| 类别 | 数量 | 原路径 |
|---|---:|---|
| L3/L4 SOP 文档（md + json） | 30 | `docs/workflows/` |
| L3/L4 工具脚本 | 13 | `layout/scripts/` |
| 逐 Skill 案例夹具 | 134 | `skills/*/tests/cases/` |
| 逐 Skill 回归测试 | 12 | `skills/*/tests/` |
| 成功案例文档 | 11 | `skills/*/examples/` |
| 仓库级测试夹具与测试 | 6 | `tests/` |
| 测试输出同步 | 15 | `under_review_skill/lute-llm-tech-research/test/` |
| 归档 Skill 快照 | 5 | `archive/2026-06/` |

## 查看与取回

- 直接浏览：本目录内即为 6 月树的原样内容（行尾已按仓库 `.gitattributes` 统一为 LF）。
- 对照原始提交：`git show 05b068d:<原相对路径>`（例如 `git show 05b068d:docs/workflows/workflow-l3-production-readonly-evidence-plan-stable.md`）。
- 若个别文件需要重新启用，逐文件评审后移入对应活跃目录并跑完整本地门禁，禁止整目录复活。
