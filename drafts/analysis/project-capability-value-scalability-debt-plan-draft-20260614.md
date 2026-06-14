---
title: 项目能力、价值、可拓展性与债务计划
doc_type: analysis
module: project-governance
topic: capability-value-scalability-debt-plan
status: draft
created: 2026-06-14
updated: 2026-06-14
owner: self
source: human+ai
---

# 项目能力、价值、可拓展性与债务计划

## 1. 证据边界

本分析基于 2026-06-14 对当前仓库的本地读取和门禁验证。

可确认事实：

- `skills/` 中有 81 个正式 Skill。
- `layout/skills_structure.csv`、`layout/skills_master_index.yaml`、`layout/routing_rules.yaml` 构成当前 Skill/图谱/路由事实源。
- `src/backend` 提供 FastAPI 只读 API。
- `src/frontend` 提供 Next.js 只读展示和路由编排界面。
- `docs/workflows/` 已沉淀大量治理、案例、L3/L2 evidence gate 文档。
- 当前自动化门禁在本地通过。

禁止过度声明：

- 不得声明当前系统已经是完整执行型工作流系统。
- 不得声明已经接入 Amazon、Keepa、Reddit、YouTube、eBay、广告账户、仓库或 ERP 等外部平台执行。
- 不得把 fixture、dry-run、sample manifest 写成真实客户数据、真实业务效果或客户授权。
- 不得把当前 L2 fixture/golden contract 直接等同于生产 L3 证据。

## 2. 当前项目一句话定位

`lute_skills_starlink` 当前是一个面向跨境电商品牌团队的 Skill 资产库、治理系统和只读工作流路由 MVP；它把 81 个 AI Agent Skill、业务图谱、路由规则和案例证据组织成可检索、可校验、可展示、可继续升级为执行工作台的 Cross-Border Growth OS。

## 3. 当前已提供的核心能力

### 3.1 Skill 资产库能力

当前正式 Skill 总数为 81。

| 维度 | 当前状态 |
|---|---:|
| 正式 Skill | 81 |
| 跨境电商 Skill | 64 |
| Skill 管理 Skill | 5 |
| 知识工程 Skill | 5 |
| 开发工具 Skill | 3 |
| 文档处理 Skill | 2 |
| 数据分析 Skill | 1 |
| 数据洞察 Skill | 1 |

能力覆盖：

- 选品：类目研究、竞品分析、JTBD、市场可行性、趋势时机。
- 上市：GTM、ICP、品牌语调、营销内容、外联队列。
- 运营：Listing、PPC、价格监控、竞品监控、订单/促销/日报/月报/季报。
- 供应链：库存预测、供应商评估、物流优化、物流追踪。
- 知识工程：语义切分、MECE 抽取、相似度分析、分类归一化、知识密度分析。
- Skill 工程：创建、诊断、评估、优化、管理、技术研究。

### 3.2 Skill 治理能力

仓库已经具备成体系的治理链路：

- `sync_skills.py`：从 `skills/*/SKILL.md` 同步结构化 CSV。
- `sync_master_index.py`：从 CSV 生成 master index。
- `validate_graph_consistency.py`：校验 Skill、图谱 code、路由规则一致性。
- `audit_skill_case_coverage.py`：审计案例覆盖。
- `audit_skill_document_debt.py`：审计文档债务。
- `validate_golden_fixtures.py`：校验 81 个 golden fixture。
- L3/L2 evidence package 系列脚本：约束只读证据、manifest、dry-run、fixture collector。

当前治理门禁结果：

| 门禁 | 结果 |
|---|---:|
| backend pytest | 11 passed |
| layout pytest | 86 passed |
| Skill pytest | 345 passed |
| frontend e2e | 9 passed, 1 skipped |
| graph consistency | passed |
| sync skills dry-run | total=81, TODO=0 |
| sync master index dry-run | skills=81, graph_code_entries=60 |
| case coverage audit | 81/81 with L3 coverage label |
| document debt audit | pass, blocking_issue_count=0 |
| golden fixture validator | 81 valid fixtures, evidence_grade=L2-fixture-or-dry-run |

说明：`case coverage audit` 的 L3 是仓库内部案例覆盖层级；`golden fixture` 的证据等级仍是 L2 fixture/dry-run，不代表真实生产读取。

### 3.3 Cross-Border Growth OS 产品 MVP 能力

当前产品实现是只读 MVP。

已实现：

- `/`：产品总览页，展示业务信号、推荐工作流、图谱路径、证据缺口。
- `/app`：驾驶舱，展示推荐工作流、风险账本、图谱健康度和近期样例。
- `/app/workflows`：工作流编排页，调用 `/api/workflows`、`/api/routing-rules`、`/api/route-intent`。
- `/app/skills`：Skill Catalog，调用 `/api/skills?limit=250`，支持搜索、业务域筛选和详情查看。
- `src/backend`：FastAPI 只读 API，读取 `layout/` 文件。

未实现：

- `/app/run`
- `/app/reports/:id`
- CSV/file upload
- `workflow_run`
- `job`
- `report`
- `SkillRunner`
- PostgreSQL/SQLAlchemy 持久化
- 外部平台真实 API 执行

### 3.4 Evidence Gate 能力

当前最成熟的治理资产是证据等级边界控制：

- Batch 1/2：repository-local read-only evidence package 和 registry。
- Batch 3：候选策略、manifest template、manifest validator、preflight SOP、intake dry-run、evidence package plan、fixture collector。
- collector fixture 已能读取本地 fixture bytes 计算 size/sha256，但仍保持 `fixture-dry-run` 和 `L2-fixture-or-dry-run`。

这套能力解决的是“不要把模拟、dry-run、fixture、只读 metadata 包装成真实业务成功”的项目治理问题。

## 4. 可以解决的具体问题

| 问题 | 当前可解决程度 | 解决方式 |
|---|---|---|
| Skill 数量增长后难以发现和复用 | 高 | CSV 索引、Skill Catalog、业务域/复杂度/关键词搜索 |
| Skill 之间关系不清 | 高 | master index、routing rules、graph consistency |
| 选品/上市/运营/供应链任务割裂 | 中 | 四条工作流模板把 Skill 组织成业务链路 |
| 用户不知道从哪个 Skill 开始 | 中 | `/api/route-intent` 基于关键词推荐入口链路 |
| Skill 缺少测试和案例沉淀 | 高 | 81 个 Skill 均已有 case、success case、pytest、golden fixture |
| 项目治理容易过度宣称能力 | 高 | evidence-grade gate、manifest validator、collector fixture |
| 文档/案例/脚本散乱 | 中高 | `docs/workflows/` 和 `layout/scripts/` 已形成批次化治理链 |
| 产品价值难以汇报 | 中 | 已有阶段汇报价值分析 workflow 和产品 MVP 页面 |

## 5. 业务价值

### 5.1 对跨境电商品牌团队

- 降低选品决策成本：把市场、竞品、VOC、供应链约束组织成可解释链路。
- 降低运营响应成本：把 PPC、Listing、价格、评价异常转成工作流入口。
- 降低上市准备成本：把产品假设转成 ICP、品牌语调、内容资产和外联任务。
- 降低知识资产流失：把方法论固化为可检索、可测试、可优化的 Skill。

### 5.2 对 AI 工作流团队

- 让 Skill 从“散文档”变成可治理资产。
- 提供 Skill 创建、评估、优化、诊断的闭环。
- 用 fixture 和 evidence gate 约束输出质量，减少“看起来会做、实际不可复核”的伪能力。
- 为后续 SkillRunner、报告生成、外部连接器提供稳定资产底座。

### 5.3 对管理层/项目汇报

- 当前项目已经具备“资产规模 + 治理门禁 + 产品入口 + 后续路线图”的可汇报结构。
- 最强价值不是单个 Skill，而是把 81 个 Skill 变成可解释的业务工作流网络。
- 风险边界清晰：当前能展示和路由，不能宣称自动执行完整业务闭环。

## 6. 可拓展性评估

### 6.1 资产层

当前 CSV/YAML 文件事实源适合 81 个 Skill 规模。扩展到 200-300 个 Skill 仍可工作，但会出现：

- 搜索仍是前端内存过滤，缺少分页、排序、权重和语义检索。
- CSV 字段会逐渐承载过多语义，难以表达版本、证据等级、运行边界、数据依赖。
- 路由规则 YAML 会随着边数增加变得难维护。

建议：保持 CSV/YAML 为源资产，同时引入派生索引层，不急于把源数据迁入数据库。

### 6.2 产品层

Next.js + FastAPI 结构清晰，适合继续扩展到 `/app/run` 和 `/app/reports/:id`。主要限制：

- Workflow 模板当前硬编码在后端 `workflows.py`，前端还有展示映射和部分静态模拟数据。
- route-intent 只是关键词计分，不是图谱推理。
- 没有持久化模型，无法记录 run/job/report。

建议：下一阶段先做“只读事实源收敛 + run/report skeleton”，再接 SkillRunner。

### 6.3 治理层

治理脚本覆盖面强，但脚本数量已经较多，且命令分散。

可拓展风险：

- 新治理链路容易继续新增脚本和文档，形成二级脚本熵增。
- evidence package、validator、collector 的 schema 可能继续分叉。
- 批次文档较多，读者需要索引才能理解当前状态。

建议：建立一个 `layout/scripts/governance_cli.py` 或等价聚合入口，统一运行 audit、evidence、sync、graph、quality summary。

### 6.4 证据层

当前 L2 fixture/dry-run 非常完整，L3 只读证据仍有限。

可拓展路径：

- 继续支持 user-provided redacted export manifest。
- 对每个真实 manifest 生成本地 evidence package。
- 保留“不嵌入正文，只记录 checksum/size/provenance”的设计。

限制：

- 没有用户真实脱敏数据时，不能提升真实业务证据等级。
- 外部平台读取和客户授权需要单独审批和日志，不应混入现有 fixture 链。

## 7. 脆弱点和债务

| 等级 | 脆弱点 | 影响 | 根因 |
|---|---|---|---|
| P0 | 产品状态文档基线过期 | 误导后续决策和汇报 | 2026-06-11 文档未同步 2026-06-14 门禁结果 |
| P0 | 当前仍不是执行型系统 | 用户可能误以为能真实运行工作流 | `/app/run`、workflow_run、job、report、SkillRunner 未实现 |
| P1 | route-intent 关键词匹配脆弱 | 多意图、低置信度、语义相似场景容易误判 | 未使用图谱权重、输入缺失、历史 run 或语义检索 |
| P1 | Workflow 模板和展示映射分散 | 新增工作流时容易前后端漂移 | 后端模板、前端翻译、静态页面数据多处维护 |
| P2 | 本地依赖和工具状态目录体积较大 | 工具扫描仍需识别保留项 | `.next`、`.DS_Store`、`__pycache__`、pytest cache 和 `tmp/` 已清理；`.venv`、`node_modules`、`.claude`、`.codegraph`、`.doctor-backup` 保留 |
| P1 | Skill 真实业务数据验证不足 | 商业效果不能被证明 | 81 个 Skill 当前主要是 fixture/golden contract，不是客户生产样本 |
| P1 | under_review 安全 Skill 未完成晋升 | 第三方 Skill 安全审计链仍不完整 | 缺 3 个真实审计样例和测试 |
| P2 | 后端缺少 ruff/mypy 门禁 | 类型和风格债务可能积累 | CI 只跑 pytest，不跑静态类型和 lint |
| P2 | 前端缺少 lint 和组件级测试 | UI 质量主要依赖 e2e | 没有 ESLint/Vitest/组件测试 |
| P2 | CI skill pytest 命令依赖 shell 展开 | 文件名含空格时会不稳 | `python -m pytest $(find ...)` 不是 null-safe |
| P2 | docs/workflows 文档数量大 | 新成员难找到“当前事实” | 缺一个项目级 current-state index |
| P2 | compatibility 声明较宽 | GPT/MiniMax bridge 可能未逐项验证 | 兼容性字段来自规范和批量治理，不等于实测 |

## 8. 未完成任务清单

### 产品未完成

1. `/app/run` 执行工作台。
2. `/app/reports/:id` 报告中心。
3. CSV/file upload endpoint。
4. `workflow_run`、`job`、`report` 数据模型。
5. Report Studio 报告骨架生成。
6. SkillRunner 接口和 2-3 个低风险本地 Skill 接入。
7. 工作流输入 schema、字段校验、缺失输入状态。

### 治理已完成

1. 更新 `docs/product/product-status-cross-border-growth-os-stable.md` 到 2026-06-14 实测状态。
2. 建立项目级 current-state index，汇总当前能力、门禁、证据等级和下一步。
3. 把 ignored cache/build 目录清理出工作区，保留本地依赖和工具状态目录。
4. 把 CI skill pytest 改为 null-safe 命令。

### 治理未完成

1. 将治理脚本聚合成统一命令入口。
2. 增加 backend ruff/mypy 和 frontend lint。

### 证据未完成

1. 收集用户真实脱敏 export + manifest。
2. 用 Batch 3 collector 生成真实本地 evidence package。
3. 为真实 package 建 validator 和 registry。
4. 明确 L3 与 L4 的审批、授权、日志和外部 side effect 边界。

### Skill 生态未完成

1. `under_review_skill/lute-skills-security-validator/` 补 3 个真实审计样例。
2. 对高价值核心链路 Skill 做真实业务样本测试，而不只依赖 golden fixture。
3. 把 compatibility 从声明型字段升级为按模型/平台的实测矩阵。

## 9. 完整计划

### Phase 0：当前事实同步（已在当前工作树完成）

周期：1-2 天。

目标：先消除“文档旧事实”和“仓库当前事实”的偏差。

任务：

- 已完成：更新产品状态文档到 2026-06-14 门禁结果。
- 已完成：新增或更新项目 current-state index。
- 已完成：记录当前边界：只读 MVP、非执行型系统、L2 fixture 完整、真实 L3 仍需用户数据。
- 已完成：清理本地 ignored 噪声目录，不改 Git 历史。

验收：

- 产品状态文档中的门禁数字与当前实测一致。
- README 指向的状态文档不再滞后。
- `git status --ignored --short` 只保留本地依赖和工具状态目录。

### Phase 1：只读 MVP 事实源收敛

周期：3-5 天。

目标：把前后端硬编码数据收敛到 API 和 `layout/` 派生事实源。

任务：

- 将前端静态 workflow display 映射收敛到后端返回结构或单一翻译配置。
- 将首页/驾驶舱的模拟 recent run、risk ledger 标注为 demo 或改为 API 派生。
- 为 `/api/health` 增加 quality gate summary。
- 为 `/api/workflows` 增加 evidence boundary、required input schema、route family metadata。
- route-intent 增加更多 low-confidence、ambiguous、多意图测试。

验收：

- 前端没有把产品事实数字硬编码在多个组件中。
- route-intent 对未匹配、歧义、多意图保持 fail-closed。
- e2e 覆盖 API 成功、API 失败、歧义和未匹配路径。

### Phase 2：Run Workspace Skeleton

周期：1-2 周。

目标：实现 `/app/run`，但只创建任务草稿，不执行外部平台动作。

任务：

- 新增 `/api/workflow-runs` 内存或文件型 prototype。
- 新增 `/api/uploads` 的本地临时上传草稿，限制文件类型和大小。
- 定义 `WorkflowRun`、`Job`、`Upload`、`ReportDraft` Pydantic schema。
- 前端 `/app/run` 支持选择工作流、填写目标、上传 CSV、显示缺失输入。
- 所有输出标注 draft/dry-run。

验收：

- 用户能从 `/app/workflows` 进入 `/app/run`。
- 系统能生成 workflow_run 草稿和 job 草稿。
- 没有外部平台 side effect。
- backend pytest、frontend e2e 增加 run workspace 覆盖。

### Phase 3：Report Studio Skeleton

周期：1-2 周。

目标：实现 `/app/reports/:id` 报告骨架和行动清单。

任务：

- 新增报告 schema：summary、evidence、actions、next_recommendations。
- 从 workflow template、input schema、Skill metadata 生成报告骨架。
- 前端报告页展示结论、证据边界、行动列表、下游推荐。
- 报告显式区分 `draft`、`fixture`、`user-provided`、`production-read-only`。

验收：

- 每个 workflow_run 能生成一个 report draft。
- 报告不编造业务结果。
- e2e 覆盖报告打开、证据边界展示、下游推荐。

### Phase 4：低风险本地 SkillRunner

周期：2 周。

目标：先接入 2-3 个纯本地、无外部 side effect 的 Skill。

建议候选：

- `ecom-csv-processor`
- `da-ecom-insights`
- `kee-taxonomy-normalizer`

任务：

- 定义 `SkillRunner` interface。
- 每个 SkillRunner 必须声明 input schema、output schema、evidence grade、side effect policy。
- 只允许读取用户上传的本地文件或 fixture。
- 输出 package 不嵌入敏感正文。

验收：

- 至少 2 个本地 Skill 可通过 `/app/run` 生成真实本地输出。
- 所有 runner 有 pytest 和 e2e。
- L2/L3 标签由证据来源自动决定，不能手写提升。

### Phase 5：真实 L3 Read-only Evidence

周期：按用户数据可用性推进。

目标：用用户提供的脱敏 export 和 manifest 生成真实本地只读证据包。

任务：

- 接收非 fixture manifest。
- 执行 manifest validator。
- 执行 Batch 3 collector。
- 生成 evidence package 和 registry。
- 建立 L3 当前状态页。

验收：

- manifest `template_manifest=false`。
- checksum/size 匹配。
- package 不嵌入正文。
- 用户显式授权本地 collection。
- 文档只声明 `L3-production-read-only`，不声明 L4/live side effect。

### Phase 6：持久化和规模化

周期：3-6 周。

目标：从只读 MVP 升级为可多人使用的工作流系统基础。

任务：

- PostgreSQL + SQLAlchemy 2.0。
- workspace、workflow_run、job、upload、report 表。
- 数据迁移和回滚策略。
- 语义检索或加权图谱路由。
- 管理后台质量摘要。

验收：

- 多个 workflow_run 可持久化。
- 报告可追溯到输入、Skill、证据包、commit。
- route-intent 质量通过离线测试集。

## 10. 推荐下一步

下一步进入 Phase 1。

推荐顺序：

1. 收敛工作流模板、图谱健康数字和前端 demo 数据到单一事实源。
2. 增加 `route_intent` 的低置信度、无匹配、歧义和多意图测试。
3. 补齐 `under_review_skill/lute-skills-security-validator/` 的真实审计样例和 tests。
4. 然后进入 `/app/run` skeleton。

理由：当前项目不是能力不足，而是事实源仍有多处表达。先收敛只读事实，再做执行工作台，避免 `/app/run` 建在静态展示数据之上。
