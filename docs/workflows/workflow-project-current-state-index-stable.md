---
title: 项目当前状态索引
doc_type: workflow
module: project-governance
topic: project-current-state-index
status: stable
created: 2026-06-14
updated: 2026-06-14
owner: self
source: human+ai
---

# 项目当前状态索引

## 1. 索引用途

本文件是 `lute_skills_starlink` 的当前状态入口索引，用于把产品状态、Skill 治理、证据等级、质量门禁和下一步计划汇总到一个可导航位置。

本文件不替代源事实文件。源事实仍分别位于：

- 产品实现状态：`docs/product/product-status-cross-border-growth-os-stable.md`
- Skill 结构事实源：`layout/skills_structure.csv`
- Skill master index：`layout/skills_master_index.yaml`
- 路由规则事实源：`layout/routing_rules.yaml`
- 目录职责边界：`docs/repo-layout.md`
- Universal Skill Schema：`docs/universal-skill-schema.md`

## 2. 当前一句话状态

当前项目是一个 Skill 资产库、Skill 治理系统和 Cross-Border Growth OS 只读工作流路由 MVP。

它已经具备 81 个正式 Skill、只读 FastAPI、Next.js 产品界面、案例资产、golden fixture 和本地质量门禁；它还不是执行型工作流系统，也没有外部平台自动执行能力。

## 3. 已实现能力索引

| 领域 | 当前能力 | 权威入口 |
|---|---|---|
| Skill 资产库 | 81 个正式 Skill；覆盖跨境电商、知识工程、Skill 管理、开发工具、文档处理、数据分析和数据洞察 | `skills/`, `layout/skills_structure.csv` |
| Skill 图谱 | master index、graph code、routing rules 形成可校验图谱 | `layout/skills_master_index.yaml`, `layout/routing_rules.yaml` |
| 治理门禁 | case coverage、document debt、golden fixture、graph consistency、sync dry-run | `layout/scripts/` |
| 产品后端 | FastAPI 只读 API，提供 health、skills、workflows、routing rules 和 route intent | `src/backend/` |
| 产品前端 | `/`, `/app`, `/app/workflows`, `/app/skills` | `src/frontend/` |
| 证据治理 | 81 个 golden fixture 有效，当前最高业务证据仍保持 fixture/dry-run 边界 | `docs/workflows/workflow-l3-golden-fixture-schema-validator-stable.md` |

## 4. 未实现能力索引

| 能力 | 当前状态 | 进入条件 |
|---|---|---|
| `/app/run` | 未实现 | ignored 噪声清理已完成；完成事实源收敛后再进入 |
| `/app/reports/:id` | 未实现 | 先完成 workflow_run/report schema |
| CSV / 文件上传 | 未实现 | 先定义 upload schema、大小限制和临时存储策略 |
| `workflow_run` / `job` / `report` | 未实现 | 先做本地 draft 模型，再决定是否持久化 |
| `SkillRunner` | 未实现 | 先接入无外部 side effect 的本地 Skill |
| PostgreSQL / SQLAlchemy | 未实现 | 等 run/report 模型稳定后再引入 |
| 外部平台 API 自动执行 | 当前不在 MVP 范围内 | 需要显式授权、side effect policy 和日志 |

## 5. 当前质量基线

2026-06-14 本地质量门禁基线：

| 门禁 | 当前结果 |
|---|---|
| backend pytest | 11 passed |
| layout pytest | 86 passed |
| Skill Python 回归测试 | 345 passed |
| graph consistency | passed |
| sync skills dry-run | total=81, TODO=0 |
| sync master index dry-run | skills=81, graph_code_entries=60 |
| skill case coverage audit | total_skills=81, with_case_tests=81, with_success_cases=81, with_py_tests=81, issue_count=0 |
| skill document debt audit | strict_gate_status=pass, blocking_issue_count=0, debt_issue_count=0 |
| golden fixture validator | valid_fixture_count=81, evidence_grade=`L2-fixture-or-dry-run` |
| frontend typecheck | passed |
| frontend build | passed |
| frontend e2e | 9 passed, 1 skipped |

说明：质量门禁证明本地仓库结构、测试和 fixture contract 当前可复核；不证明外部平台执行、客户生产效果、真实授权或 live side effect。

## 6. 证据等级索引

| 证据层 | 当前项目状态 | 禁止升级的说法 |
|---|---|---|
| 项目内 case coverage L3 | 81 个 Skill 均有案例、success-case、Python 回归测试 | 不等于 `L3-production-read-only` |
| `L2-fixture-or-dry-run` | 81 个 golden fixture 均有效 | 不等于客户证据、生产读取或业务收益 |
| repository-local L3 package | 只覆盖仓库本地 artifact 只读包 | 不等于外部系统生产读取 |
| `L3-production-read-only` | 需要用户真实脱敏 export + manifest | 当前不得泛化声明 |
| `L4-authorized-live` | 需要显式授权和已记录 live side effect | 当前不得声明 |

## 7. 当前脆弱点索引

| 等级 | 问题 | 当前处理状态 |
|---|---|---|
| P0 | 产品仍不是执行型系统 | 已在产品状态文档中明确边界 |
| P1 | 前端存在静态展示数据 | 待进入事实源收敛阶段 |
| P1 | route-intent 仍是关键词匹配 | 待增加低置信度、无匹配、歧义和多意图用例 |
| P1 | 真实业务数据验证不足 | 等用户提供脱敏 export 和 manifest |
| P1 | `under_review_skill/lute-skills-security-validator/` 未晋升 | 待补 3 个真实审计样例和 tests |
| P2 | ignored 噪声已收敛 | 低风险缓存、构建物和临时输出已清理；本地依赖和工具状态目录保留 |
| P2 | 后端/前端静态质量门禁仍可增强 | 后续补 ruff/mypy、frontend lint 或组件测试 |

## 8. 下一步执行顺序

按当前风险和依赖关系，继续以下顺序：

已完成：清理本地 ignored 噪声目录，不改 Git 历史。

1. 收敛工作流模板、图谱健康数字和前端 demo 数据到单一事实源。
2. 增加 `route_intent` 的低置信度、无匹配、歧义和多意图测试。
3. 补齐 `under_review_skill/lute-skills-security-validator/` 的真实审计样例和 tests。
4. 进入 `/app/run` skeleton。

## 9. 使用规则

- 问“当前做到哪一步”时，先读本文件，再读产品状态文档。
- 问“能否执行真实业务动作”时，先读证据等级索引，默认 fail-closed。
- 问“下一步做什么”时，按第 8 节顺序推进，除非用户显式改变优先级。
- 更新本文件时，必须先重新验证对应状态，不能把历史测试结果当成当前事实。
