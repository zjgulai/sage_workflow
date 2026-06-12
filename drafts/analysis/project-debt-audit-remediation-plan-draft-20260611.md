---
title: 项目债务深度审计与整合治理计划
doc_type: analysis
module: project-governance
topic: debt-audit-remediation-plan
status: draft
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# 项目债务深度审计与整合治理计划

## 1. 审计结论

当前项目不是失控状态。核心 Skill 资产、layout 索引、后端 API、前端主要页面和回归测试均处于可运行状态。

真正债务不在“代码大面积坏掉”，而在四个结构性断点：

1. 产品文档已经进入 Cross-Border Growth OS 形态，但代码仍停在只读路由展示 MVP。
2. 本地质量门禁完整，但 GitHub Actions 没有覆盖这些门禁。
3. `layout/`、后端模板、前端展示文案之间存在事实源双轨。
4. 根目录和知识资产仍有历史遗留区，README/CLAUDE/孵化状态和当前仓库状态不一致。

反面论证：也可以认为“本地测试全绿，所以暂不处理债务”。这个判断只在短期演示成立；一旦继续新增 Skill、工作流执行、上传、报告和安全审计能力，当前的 CI 缺口、状态文档漂移和事实源双轨会放大维护成本。

## 2. 当前事实底图

### 2.1 产品状态

已实现：

- `/`：交互式中文总览页，基于业务信号展示推荐工作流、路径、证据缺口和行动。
- `/app`：驾驶舱，展示推荐工作流、风险账本、图谱健康度和近期执行样例。
- `/app/workflows`：读取 FastAPI `/api/workflows`、`/api/routing-rules`、`/api/route-intent`，展示路由、节点和下一步动作。
- `/app/skills`：读取 FastAPI `/api/skills?limit=250`，支持 Skill 搜索、筛选和详情选择。

未实现：

- PRD 中的 `/app/run`。
- PRD 中的 `/app/reports/:id`。
- CSV 上传、`workflow_run`、`job`、`report`、`Upload` 持久化模型。
- `SkillRunner` 真实执行接口。
- PostgreSQL、SQLAlchemy、Zustand、React Flow、TanStack Table 等架构文档中列出的后续能力。

### 2.2 资产状态

- 正式 Skill：81 个目录、81 个 `SKILL.md`、81 个 `README.md`。
- `layout/skills_structure.csv`：81 行，与 `skills/` 目录一致。
- `layout/skills_master_index.yaml`：81 个 skill，60 个 graph code。
- `layout/routing_rules.yaml`：48 条路由规则。
- 孵化 Skill：`under_review_skill/lute-skills-security-validator` 1 个，结构校验通过，但缺少晋升所需的 3 个真实审计样例和 tests。

### 2.3 验证状态

本轮本地验证结果：

| 门禁 | 结果 |
|---|---|
| `uv run pytest` in `src/backend` | 8 passed，1 个 Starlette/httpx deprecation warning |
| `python3 -m pytest tests/layout` | 7 passed |
| `python3 layout/scripts/validate_graph_consistency.py` | passed |
| `python3 layout/scripts/sync_skills.py --dry-run` | total=81，TODO=0 |
| `python3 layout/scripts/sync_master_index.py --dry-run` | skills=81，graph_code_entries=60 |
| `python3 -m pytest skills/*/tests/test_*.py` | 76 passed |
| `pnpm typecheck` | passed |
| `pnpm build` | passed |
| `pnpm test:e2e` | 9 passed，1 skipped |

注意：一次并发运行 `pnpm build` 和 Playwright dev server 时出现过 `/_document` 构建假阳性；单独重跑后通过。结论是验证流程应避免共享 `.next` 目录并发写入。

### 2.4 工作树状态

当前未跟踪文件：

- `core_skills_library/跨境电商AI skills 日报20260606.md`
- `drafts/analysis/session-codex-context-summary-draft-20260605.md`
- `drafts/analysis/.session-codex-context-summary-draft-20260605.md.baiduyun.uploading.cfg`

这些文件未由本次审计创建，不应静默删除或迁移。后续处理需要单独确认。

## 3. 债务诊断

### 3.1 技术债务

| 编号 | 债务 | 证据 | 风险 | 优先级 |
|---|---|---|---|---|
| T1 | 路由仍是关键词匹配，不是真正图谱推理 | `WorkflowService.route_intent()` 使用静态 `INTENT_KEYWORDS` | 复杂意图、多意图、歧义意图会被硬路由；无匹配默认 `product_selection` 仍给 0.54 置信度 | P1 |
| T2 | 路由规则缓存不会热刷新 | `RoutingRulesService.rules_response` 使用 `cached_property`，Skill CSV 有文件签名刷新但 YAML 没有 | 修改 `layout/routing_rules.yaml` 后服务进程不重启会返回旧规则 | P1 |
| T3 | 工作流模板硬编码在后端代码 | `WORKFLOW_TEMPLATES` 位于 `src/backend/app/services/workflows.py` | 工作流配置不能由 `layout/` 治理，后续与文档/图谱漂移 | P1 |
| T4 | 前端仍保留静态预览事实源 | `src/frontend/lib/workflow-data.ts` 与后端模板、首页数字并存 | 产品指标和工作流定义可能双写漂移 | P1 |
| T5 | 执行域未实现 | 无 `/app/run`、上传、任务、报告、SkillRunner | 产品还不是完整“工作流 OS”，仍是路由展示层 | P2 |
| T6 | API 错误契约较薄 | `requestJson()` 只抛 status/statusText；后端异常未统一结构化 | 用户侧和测试侧难以区分数据缺失、配置错误、服务不可用 | P2 |
| T7 | 依赖维护未制度化 | `next info` 提示 Next 15.5.18 已非最新；无升级策略 | 长期滞后后升级成本上升 | P3 |

### 3.2 工程债务

| 编号 | 债务 | 证据 | 风险 | 优先级 |
|---|---|---|---|---|
| E1 | CI 没有覆盖真实质量门禁 | `.github/workflows/` 只有历史同步 workflow | 本地全绿无法自动保护主分支 | P0 |
| E2 | 缺少统一根级质量命令 | 测试分散在 backend、frontend、layout、skills | 新协作者容易漏跑关键门禁 | P1 |
| E3 | package scripts 与文档不一致 | 架构文档要求 `pnpm lint`、`pnpm test`，`package.json` 只有 `typecheck/build/test:e2e` | 文档命令不可执行，造成交付误判 | P1 |
| E4 | Python 测试环境不统一 | 后端用 `uv` 跑 Python 3.14；根测试用系统 Python 3.9 | 依赖和类型行为可能不一致 | P2 |
| E5 | 构建和 e2e 并发会互相污染 `.next` | 本轮并发验证曾触发构建假阳性 | CI 若并发复用目录，会出现偶发失败 | P2 |
| E6 | Skill tests 只有部分是真测试，很多是 `.gitkeep` | 91 个 tests 文件中大量 `.gitkeep`/Markdown 场景，Python 回归测试 12 个文件 | 结构合规强，行为回归覆盖有限 | P2 |

### 3.3 项目管理债务

| 编号 | 债务 | 证据 | 风险 | 优先级 |
|---|---|---|---|---|
| P1 | README 与当前孵化状态不一致 | README 写 `under_review_skill/` empty；实际存在 `lute-skills-security-validator` | 新协作者误判当前项目状态 | P1 |
| P2 | CLAUDE.md 项目名和定位滞后 | CLAUDE.md 写 `lute-skills-create`，而当前仓库和 README 为 `lute_skills_starlink` | Agent 上下文漂移，影响后续协作判断 | P1 |
| P3 | 产品路线图缺少“已实现/未实现”状态层 | PRD 和架构包含 Phase 3/4，但代码只到 Phase 1/2 | 容易把规划当成交付物 | P1 |
| P4 | 当前分支承载多类工作 | 最近提交同时有前端、架构图谱、阶段汇报、Skill 价值入库 | 后续回滚和评审粒度变粗 | P2 |
| P5 | 未跟踪文件没有处理决策 | 日报、会话摘要、上传 cfg 未分类入库 | 容易继续污染知识资产区 | P2 |

### 3.4 文档管理债务

| 编号 | 债务 | 证据 | 风险 | 优先级 |
|---|---|---|---|---|
| D1 | 正式文档基本有元信息，但关键入口例外未说明 | `docs/` 9 个 Markdown 中 8 个有 frontmatter，`docs/universal-skill-schema.md` 没有 | 元信息规范存在局部例外，但没有白名单 | P2 |
| D2 | `logs/` 是 tracked 顶层历史目录 | 4 个 tracked Markdown 位于 `logs/` | 与当前根目录治理规范冲突 | P2 |
| D3 | `core_skills_library/` 仍接收日报类文件 | 未跟踪 `跨境电商AI skills 日报20260606.md` 位于根部 | 方法论参考库继续混入运营日报 | P1 |
| D4 | `layout/graph-testing/` 报告无统一元信息 | 43 个 layout Markdown 无 frontmatter，多为测试产物 | 若视为正式治理产物，检索和状态判断不足 | P3 |
| D5 | 孵化区总 README 无元信息 | `under_review_skill/README.md` 无 frontmatter | 不影响运行，但违反新建正式/草稿 Markdown 规范 | P3 |
| D6 | 忽略文件覆盖不足 | `.uploading.cfg` 没有全局忽略，导致 drafts 出现上传中 cfg | 云同步中间产物容易进入 Git 状态 | P2 |

### 3.5 脆弱点债务

| 编号 | 脆弱点 | 证据 | 风险 | 优先级 |
|---|---|---|---|---|
| F1 | 单一事实源边界不硬 | `layout/`、后端模板、前端静态文案共同表达工作流 | 增量修改后 UI、API、文档数字不一致 | P1 |
| F2 | 安全审计能力尚未纳入发布门禁 | `lute-skills-security-validator` 在 under_review，缺 tests 和真实样例 | 第三方 Skill 入库时缺少稳定安全 gate | P1 |
| F3 | “0 错误”是手动报告，不是自动状态 | `docs/skill-doctor-batch-report-current.md` updated=2026-06-03；UI 硬编码“0 错误” | UI 可能展示过期健康状态 | P1 |
| F4 | API 默认乐观 | 意图无匹配仍路由到选品判断链 | 用户会把低证据推荐当成系统判断 | P1 |
| F5 | 质量门禁依赖个人记忆 | 本地命令全绿，但 CI 未固化 | 规模扩大后回归风险上升 | P0 |

## 4. 整合方案

### 4.1 总体策略

先收敛事实源和门禁，再推进产品执行能力。不要先做 `/app/run`，否则会把当前的路由漂移、状态漂移和安全 gate 缺口带进更复杂的执行链路。

### 4.2 四条治理工作线

| 工作线 | 目标 | 核心产出 |
|---|---|---|
| A. 质量门禁工程化 | 本地绿变成 CI 绿 | GitHub Actions、根级质量命令、验证文档 |
| B. 事实源收敛 | 工作流、数字、健康状态只从可信源生成 | `layout` 工作流模板、后端读取、前端去硬编码 |
| C. 产品状态收口 | 明确 MVP 已交付和未交付边界 | 产品状态文档、README/CLAUDE 更新、路线图 gate |
| D. 安全与文档治理 | 防止新增资产污染和不安全 Skill 入库 | security validator 样例/tests、忽略规则、归档策略 |

## 5. 分阶段计划

### Phase 0：冻结基线

目标：把当前可运行状态固化下来。

任务：

- 新增或更新质量门禁清单，包含本轮已通过的 9 类命令。
- 明确不得并发运行 `pnpm build` 与 Playwright dev server 共享 `.next`。
- 记录当前产品范围：已交付 `/`、`/app`、`/app/workflows`、`/app/skills`；未交付 `/app/run`、`/app/reports/:id`。

退出标准：

- 任一协作者能按同一清单复现本轮绿色结果。

### Phase 1：CI 与质量门禁

目标：消除最高优先级工程脆弱点。

任务：

- 新建 CI workflow，至少运行：
  - backend pytest
  - layout pytest
  - Skill Python 回归测试
  - graph consistency
  - sync dry-run
  - frontend typecheck
  - frontend build
  - frontend e2e
- 增加根级脚本或文档化命令，避免漏跑。
- 给 frontend 增加 `lint` 或从文档中移除 `pnpm lint` 要求。

退出标准：

- PR 不再依赖手工说明“我本地跑过”。

### Phase 2：事实源收敛

目标：减少 UI/API/docs 三方漂移。

任务：

- 将工作流模板从后端代码迁到 `layout/` 下的结构化文件，或明确 `workflows.py` 是唯一源。
- 前端 app 页只消费 API；首页保留演示场景，但不硬编码资产统计数字。
- 后端为 routing rules 增加文件签名刷新机制。
- `route_intent` 遇到无匹配或多意图时返回低置信度/ambiguous，而不是默认选品链。
- UI 的“81/60/48/0 错误”改为 API 或构建时生成。

退出标准：

- 修改一个 workflow 或 Skill 统计后，不需要改三处代码/文档。

### Phase 3：项目状态与文档收口

目标：让文档描述当前事实，而不是历史意图。

任务：

- 更新 README：孵化区不再写 empty，补 `lute-skills-security-validator` 状态。
- 更新 CLAUDE.md：修正项目名和 Cross-Border Growth OS 现状。
- 补一个产品状态页，明确每个 PRD 页面/能力的状态：done / partial / planned / blocked。
- 决策未跟踪文件：
  - 日报进入 `archive/docs/`、`drafts/analysis/` 或仓库外部 wiki。
  - 会话摘要确认是否保留。
  - `.uploading.cfg` 进入忽略规则或清理。

退出标准：

- 新协作者只读 README、repo layout 和产品状态页，不会误判当前项目。

### Phase 4：安全审计能力晋升

目标：把 `lute-skills-security-validator` 从“结构合格”推进到“行为可信”。

任务：

- 增加至少 3 个真实审计样例。
- 补 P1 风险样例和低风险通过样例。
- 增加 tests 或 eval prompts，验证 P0/P1/P2/P3 分级稳定。
- 将安全审计纳入第三方 Skill 入库流程。

退出标准：

- 安全 validator 能区分安全风险、结构问题、内容质量问题，不与 `lute-skills-doctor` 和 `lute-skills-eval` 职责混淆。

### Phase 5：产品执行层

目标：从“路由展示 OS”推进到“工作流执行 OS”。

任务：

- 实现 `/app/run` 的目标选择、输入表单、缺失输入确认和任务草稿。
- 后端增加 `workflow_run`、`job`、`report` 的最小内存模型或持久化模型。
- 实现 Report Studio 报告骨架，不伪装外部 API 执行成功。
- SkillRunner 先接 2-3 个低风险本地脚本型 Skill。

退出标准：

- 用户能从一个业务目标创建任务草稿，并得到可解释报告骨架。

## 6. 优先级排序

第一优先级：

1. 建 CI 门禁。
2. 修 README/CLAUDE/产品状态漂移。
3. 收敛 workflow 和健康数字事实源。
4. 修 route intent 的默认乐观路由和 routing rules 缓存。

第二优先级：

1. 孵化区安全 validator 补样例和 tests。
2. 清理或归档未跟踪日报/会话摘要/上传 cfg。
3. 补齐文档元信息例外策略。

第三优先级：

1. 依赖升级策略。
2. `/app/run` 和 Report Studio。
3. PostgreSQL/SQLAlchemy/SkillRunner。

## 7. 不建议做的事

- 不建议先大规模搬目录。当前核心资产是稳定的，先补门禁和状态文档。
- 不建议直接删除 `logs/`、`core_skills_library/` 或未跟踪文件。需要先确认保留价值和归档目标。
- 不建议马上接外部平台 API。当前最短路径是先完成任务草稿、报告骨架和本地低风险 SkillRunner。
- 不建议把所有 Markdown 强行补 frontmatter。应先定义例外：README、SKILL 子资源、测试样例、归档快照是否需要元信息。

## 8. 下一步决策

建议下一轮直接执行 Phase 1 和 Phase 3 的低风险部分：

1. 新增 CI workflow。
2. 更新 README 和 CLAUDE.md 的当前状态。
3. 新增产品状态文档。
4. 增加 `.uploading.cfg` 忽略规则。

这些动作不会改变产品行为，但会显著降低后续开发和协作误判。
