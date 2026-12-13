---
title: Sage Workflow 能力图谱与待办总账
doc_type: review
module: repository-governance
topic: capability-map-and-backlog
status: stable
created: 2026-12-14
updated: 2026-12-14
owner: self
source: ai+human
---

# Sage Workflow 能力图谱与待办总账 — 2026-12-14

## 0. 盘点口径

本文件基于 2026-12-14 对 `/Users/pray/project/Sage_hub/sage_workflow`（main @ `ed0f743d`）的三路并行实测调研 + 生产站只读探测 + `zjgulai/Sanbao` 仓库抓取，**所有数字为实测而非文档转述**。与既有权威待办 `docs/reviews/lute-pending-inventory-20261210.md` 的关系：本文件取代其"开放任务"部分，12-11 批次闭环记录仍然有效（见 §4）。

关键背景事实（本轮确认）：

- 本仓为 `zjgulai/sage_workflow.git` 的 `main` 分支，12-07 独立化迁移后的法定归宿（`docs/migration/2026-12-07-sage-workflow-independence-migration.md`）。
- 另存在历史工作副本 `/Users/pray/project/QoderWork/sage_workflow`，其 `docs/plan/`、`docs/design/`、`docs/reviews/2026-12-12+`、ADR 编号至 0025 的产物**未进入本仓**（本仓 ADR 止于 0005）。两副本文档体系已分叉，回收对账见 §5。
- 生产站 `https://workflow.sagegogo.com` 实测（2026-12-14 只读 GET）：`/api/health` `skills_count=251`；`/api/market/v1/skills.json` `total=251`、`adapter=generic-skill-catalog-v1`、`$schema=sanbao-market-catalog.v2`、`catalog_sha256≈1cdb5884…`。

## 1. 能力图谱总览

成熟度分级：**生产可用**（线上跑着）/ **功能完整未验证**（代码与测试齐备、真实链路未验证）/ **部分实现** / **仅文档**。

| # | 能力域 | 成熟度 | 核心证据 |
|---|---|---|---|
| 1 | Skill 资产与元数据 | 生产可用 | `skills/` 251 个含 SKILL.md 目录；manifest 250/251；README 251/251；tests 81 个技能带 |
| 2 | 治理脚本 + 门禁 | 生产可用（本仓最强层） | `scripts/gate.py` 基础 22 项 + `--full` 3 项 = 25 项实跑全绿；route-bench 阈值 0.94 |
| 3 | Runtime Registry / Graph | 生产可用（覆盖面窄） | `layout/skill_runtime_registry.yaml` 251 条，74 typed 契约 / 72 入口 / 72 策略；node-map 254 行 = 78 归图 + 176 CATALOG_UNASSIGNED；84 边；17 route 行 / 4 命名 route |
| 4 | Backend API | 功能完整未验证 | `src/backend/app/api/` 18 模块 / 90 endpoints（market 9 个）；`src/backend/tests/` 14 文件 / 307 用例；`skill_runner.py` 709 行含 60s 预算 + AST 审计 |
| 5 | Frontend 商店与工作台 | 生产可用 | 20 个 page.tsx；`market/page.tsx` 626 行调真 API；零 mock（grep 无命中）；Cmd+K 真实实现 |
| 6 | Sanbao 输送链（单 skill 维度） | 功能完整、供给侧在线 | `skills/_shared/market_compiler.py` 570 行编译器；生产 feed 251 条在线；`presets/` 53 专家 + 8 workflow + assembly-index；`assets/sanbao-alignment.json` 377 条归位 |
| 7 | 工作流表达与导出 | 孵化中 | `presets/workflows.json` 8 家族为静态归组（无 next/condition 语义）；4 条 route 全在 CBEC 单图；**无「graph→可投递 workflow」导出器** |
| 8 | 专家（persona）供给 | 部分实现 | 53 席 `presets/experts/AGT-*.md`（`build_presets.py` 生成，含已装/待物化两段）；对端 Sanbao 中 53 席为构建期产物且 `design_only / productionAuthorized=false` |
| 9 | 工具链 creator | 生产可用 | `validate-skill.py` 574 行真实校验器 + 2 个回归测试文件 |
| 10 | 工具链 eval / opt | **仅文档** | 两技能 `scripts/` 是同一份 50 行 creator 副本（md5 相同）；六维评分与 Auto-Fix 无代码实现，属提示词级约定 |
| 11 | xpert 考卷资产 | 功能完整未验证 | `xpert/`（外部仓快照，见 `xpert/SOURCE_PROVENANCE.json`）+ `xpert-skills/` 766 个 tid 证据包；exam-pack `--check` 已进 gate；真实平台提交仅 7 题 |
| 12 | 数据持久化 / 多租户 | 部分实现 | `data/lute_starlink.db` 15 表 schema 齐备，**14 表为 0 行**（仅 `skill_market_telemetry=4`）；与 `data/refinery/` 56 个文件目录未对账 |
| 13 | VOC 真实执行质量 | 外部阻塞 | discovery 真实样本 1 例；paired arms 0/2、盲评 0/1；授权 packet 全部 `content_only_no_submission`（S2 = blocked） |
| 14 | 文档与仓库事实同步 | 欠账（本轮起修） | 详见 §2.1 |

## 2. 待办总账

### 2.1 P0 — 事实同步（必须做，纯机械 + 一次裁决）

1. **QoderWork 副本对账与回收**：§5 清单执行；回收文档保留原编号并加 `provenance` frontmatter；本仓新文档（含本文件）采用全局续号策略。→ 票 T8 批 3（用户侧操作）。
2. **状态数字同步**：README/CLAUDE.md 中 249→251、252→254 node rows、174→176 quarantined、33→90 endpoints（9→18 模块）、12→20 pages、5→15 models、孵化包 5→3（两张 crisis checklist 已于 12-11 晋升）。其中数字与失效表述本轮已顺手修（commit 批 1），完整扫残留归 T8。
3. **发布验收证据回写**：`docs/deploy/workflow-sagegogo.md` 验收清单 8 项全部未勾，12-11 会话中做过发布但未落盘。本轮生产实测 251/251 可作部分证据，剩余页面级验收随 T10 真机验收一并回写。
4. **`_shared` 清单修正**：CLAUDE.md 点名的 `csv_utils/file_utils/json_utils/excel_utils/dataframe_utils` 全仓 0 引用；真实高复用模块为 `llm_pipeline`(32) / `logging`(34) / `s5_contract_harness`(72) / `data_validator`(19) 等。处置建议（T8 裁决）：删除孤儿模块或迁入 `core_skills_library/` 注档。

### 2.2 P1 — 输送平台主线（本期承诺）

1. **工作流编排 skill 导出器**（T9）：`presets/workflows.json` 8 家族 → 8 个 `workflow-*` 编排说明书 skill 进 `skills/`，随 feed 送达（251→259）。
2. **Sanbao 真机送达验收**（T10）：真实 Sage 0.2.6 实例添加本站源，完成搜索→预览→安装→热发现，证据落仓。
3. **Sanbao 协议 RFC 落盘**（T11）：`sanbao-preset-catalog-v1` 全量设计文档 + feed 可选字段预留（`presetUrl`/`expertBundleUrl`/`kind`），PR 延至对端窗口。

### 2.3 P2 — 治理与工程质量（排入 roadmap，不阻塞本期）

- 176 个 CATALOG_UNASSIGNED 节点分批语义归图（S4 前置，人工裁决密集型）。
- lute-skills-eval / lute-skills-opt 从提示词级升级为可执行实现（评分器、批量报告、auto-fix 引擎）；在实现前，CLAUDE.md「Automatic optimization」表述降级为「提示词级」——**表述改写属定位决策，待用户裁决后执行**。
- xpert 考卷链接入输送/晋升链（当前 766 考卷仅 exam-pack `--check`，真实提交 7 题）。
- 工作树卫生：`layout/benchmarks/` 45 项未跟踪随机后缀目录（约 56 目录）、3 处 `.DS_Store`、根 `test_tier3_functional.py`（501 行）、`src/backend/app/models/workspace.py.tmp` 残留、`docs/deployment/` vs `docs/deploy/` 双目录合并、`graph-node-map.csv` 中 `SIF`/`SSE` 重复行。
- DB 与文件系统对账：`data/refinery/` 56 孤立目录 vs 14 张空表；删除与否留用户决定。
- S3 效率观测（p50/p95、cost/success、trace ID）、前端死代码 `src/frontend/lib/workflow-data.ts`（241 行 0 消费者）清理。

### 2.4 P3 — 外部依赖（显式 blocked，不计逾期）

- VOC 采集授权全链：YouTube 组织法定名称、owner/reviewer 链、业务/法务/采购批准、对外提交单独授权、真实 reviewed 样本导入、prompt/rubric/provider 业务批准、paired arms 与盲评（权威清单 `layout/benchmarks/voc-execution-quality-review.yaml` 仍 `awaiting_authorization`）。
- 四个 VOC candidate 互斥/并行/顺序 handoff 裁决；`voc-comment-analysis` route 是否新增。
- 误触发成本 / top-k / 阈值业务批准；S6 业务窗口 baseline（需 workflow owner）。

### 2.5 观察名单 — 旧 backlog（先重估再立项）

知识图谱节点编辑、SQLite→PostgreSQL、市场安装管道增强、定时巡检、多租户 RBAC、外部 API 真实对接、单测覆盖率目标、移动端体验（源自 2026-06 文档，`lute-pending-inventory-20261210.md` §P3 原则：不复活旧 Wave 计划）。

## 3. 外部关键约束（Sanbao / Sage 客户端实况，2026-12-14 抓取）

- **远程消费面唯一**：技能目录走 `generic-skill-catalog-v1` adapter；归一化 slice 5000 条、缓存 TTL 5min、每 kind 仅一个 active 自定义源（`$SAGE_ROOT/extensions/market-sources.json`，0600 原子写）。
- **安装只物化单文件**：两阶段零信任预览（对端 `ADR-0532`），`safe-fetch` 强制 HTTPS + SSRF 防护 + body ≤4MB + 重定向 ≤3 跳，SKILL.md fetch 上限 256KB，`previewId` 5 分钟一次性消费即焚。远程路径 `skillFiles` 恒为单文件 → 本站 `bundle.zip` **有产无消**，72 个脚本入口经远程 feed 不落地；客户端明示「无代码执行权限」。
- **技能本体语义**（对端 `ADR-0517` D2/D5）：安装 = 文件物化进 Sage 技能根 + `watch` 热发现；无载荷条目维持「市场服务未接通」诚实态，声明行不再冒充安装。
- **专家维度无远程通道**：53 席是对端构建期生成物（registry→generated.ts 纯函数派生，受 `expert-registry-bundles` 门禁），当前 `design_only / productionAuthorized=false / 已安装技能 0`；Tier E（11-14）已删除 presets/importer 体系；唯一可编程面是本地手工 custom expert（字段上限极窄且明示「catalogue data, not a runtime grant」）。
- **我们自造的接收端无调用方**：`/v1/presets.json`、`/v1/experts/{id}/bundle.json`、`POST /v1/check-updates`、`POST /v1/install/{id}` 对端零引用——供给侧能力真实，送达语义未闭合。
- 别名双轨风险：`LUTE_TO_SANBAO_BRIDGE` 78 条 + 前缀剥离依赖对端 `skill-map.json`(251)/`role-assignments.json`(299) 不漂移，本侧无契约快照与 CI 联动。

## 4. 已闭环、勿重复计入

- 生产发布滞后 81→249（12-11 批次闭环，现值 251）；GitHub `#18–#22`、`#31` 已关闭；`.gitignore` 补齐；`scope_fix*` 移入 `tmp/outputs/`；`voc-single-post-intelligence-mining` 归图 CBEC_CROSS_BORDER（代号 DSP，未加边）；两张 crisis checklist 已晋升正式目录（`eval/reports/2026-12-11-checklist-promotion-evals.md`：candidate 24/25 vs no_skill 14/25）。
- `docs/repo-layout.md` §待执行清理项 6 条全部 `[x]`；`docs/deployment/production-deploy-todo-20260630.md` 主体 completed（仅剩两条服务器运维风险）。
- `docs/plans/external-skill-refinery-tickets.md` T1–T7（#24–#30）与 `sanbao-ecosystem-scale-tickets.md` S1–S6（#32–#37）对应能力已落地，**tracker 未收口标 done**（T8 批 1 一并处理）。

## 5. QoderWork 副本回收对账清单

在 `/Users/pray/project/QoderWork/sage_workflow` 执行以下命令导出清单，与本仓逐项比对后，将仍有效的文档 `cp` 入本仓对应目录（保留原文件名与编号，frontmatter 追加 `provenance: qoderwork-copy-20261214`）：

```bash
cd /Users/pray/project/QoderWork/sage_workflow
find docs task-queue.json -name '*.md' -o -name '*.json' 2>/dev/null | \
  while read f; do [ -f "$f" ] && stat -f '%Sm %N' -t '%Y-%m-%d' "$f"; done | sort -r
```

已知需重点对账（前次会话可见、本仓缺失）：

- `task-queue.json`（P0/P1 优先级队列，12-10 惯例：P0 只合 main、P0+P1 全闭环才发布）
- `docs/adr/ADR-0006..0025`（含 0024 xpert-exam-pack-acceptance、0025 workflow-delivery）
- `docs/design/2026-12-11..14-*`（含 expert-pdp 系列、workbench-rail-symmetry、store-discovery）
- `docs/plan/2026-12-11..14-*`（含 release-acceptance、organic-funnel、full-journey-visibility、website-ecosystem-integration、to-spec/to-ticket issues）
- `docs/reviews/2026-12-10..14-*`（含 local-backlog-triage、release-acceptance-readiness-review、release-full-acceptance-review、post-release-review）
- `docs/competitor/`、`docs/roadmap-materials/`、`scripts/` 下新增脚本（如 `search-skill-*.py`、`gen-skill-illustrations.py`、`render_pdp.py` 等 12-11 后新增）

回收后的处置三态：仍有效→迁入本仓；已被取代→归档 `docs/archive/` 并注明；废弃→不迁。

## 6. 风险登记（与待办编号对应）

1. **口径漂移是系统性债务**：每次技能晋升都要人肉追改数字；建议 T8 引入 `scripts/sync_docs_scale.py`（从 registry/feed 取数生成数字段）或在 review 惯例中固化「实测快照」口径（本文件即此实践）。
2. **eval/opt 文档与事实不符**属可信度风险：对外叙事（CLAUDE.md、README「Automatic optimization」）当前强于实际。
3. **输送终点未通电**：对端专家体系 `design_only`，feed 送达 ≠ 消费，真机验收（T10）是本期唯一能拿到的送达证据。
4. **新增 8 个 workflow skill 会进路由基准分母**：`route-bench-lexical-gate 0.94` 有回归风险，T9 必须带 benchmark 分片与负向触发用例。
