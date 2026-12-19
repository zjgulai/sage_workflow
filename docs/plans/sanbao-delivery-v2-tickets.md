---
title: Sanbao 输送平台 V2 — 垂直切片 Tickets（T8–T12）
doc_type: plan
module: lifecycle
topic: sanbao-delivery-v2-tickets
status: active
created: 2026-12-14
updated: 2026-12-20
owner: self
source: ADR-0026
---

# Sanbao 输送平台 V2 — Tracer-Bullet Tickets

> 上游架构：`docs/adr/ADR-0026-sanbao-two-track-delivery-platform.md`
> 上游规格：`docs/product/sanbao-delivery-platform-v2.md`（GitHub Spec #38）
> 编号接续：前代 #31–#37 已收口；本计划占用 **#39–#43**（#43 为 route-bench 零回归收口票，本会话新增）。这些是文档内部票号，非 GitHub issue。
> 门禁惯例：每票收口跑 `python3 scripts/gate.py --full`；P0 只合 main；P0+P1（本计划 T8–T10）全闭环才执行发布与真机验收后的口径回写。

## 依赖拓扑（Blocking DAG）

```text
T8 (#39) P0 机械修实（口径/卫生/对账/QoderWork 回收）
 └──▶ T9 (#40) 编排编译器 + feed 扩展 + 契约快照 + 路由零回归
       └──▶ T10 (#41) Sage 真机送达验收 + 发布证据回写
                    │
T11 (#42) 协议 RFC ─┘（T11 仅依赖 T8，可与 T9/T10 并行；不阻塞发布）

T12 (#43) route-bench 零回归收口 ◀── 依赖 #40 的 259 catalog；#40 的「route-bench 8 新分片零回归」验收项待此票关闭后才成立
```

## Ticket 清单

| 编号 | Issue | 标题 | Blocked by | 端到端用户可见交付 |
|---|---|---|---|---|
| **T8** | `#39` | P0 事实同步与工作树卫生 | None | README/CLAUDE/权威待办与仓库实测一致（251/254/176/90/18/20/15/3）；工作树无未跟踪噪声；QoderWork 副本有效文档回收归档；旧 tracker（#24–#37）收口标 done。 |
| **T9** | `#40` | 工作流编排 skill 导出器 + feed 向后兼容 + 对端契约快照 | `#39` (T8) | `skills/workflow-*` ×8 由 `build_workflow_skills.py --check` 生成并进 gate；生产 feed `total=259`、编排条目带 `kind/presetUrl/expertBundleUrl`；`sources/sanbao/contract/` 快照校验 78 条桥接别名；route-bench 8 新分片零回归。 |
| **T10** | `#41` | Sanbao 真机送达验收与发布证据回写 | `#40` (T9) | 真实 Sage 0.2.6 添加本站源，搜索/预览/安装 `workflow-market-selection` 等 ≥2 条并 `watch` 热发现成功；`docs/reviews/sanbao-real-device-delivery-202612xx.md` + `assets/evidence/` 落盘；`docs/deploy/workflow-sagegogo.md` 验收 8 项勾选并补 evidence 段。 |
| **T11** | `#42` | `sanbao-preset-catalog-v1` 协议 RFC 落盘 | `#39` (T8) | `docs/product/sanbao-preset-catalog-rfc-v1.md` 完成（payload 契约 JSON Schema、与对端 ADR-0517/0532 对齐、迁移分阶段、失败语义），可直接作为对端 ADR 提案材料；不建对端分支。 |
| **T12** | `#43` | route-bench 零回归收口（catalog 249→259 后重锚基准） | `#40` (T9) | `python3 scripts/route_bench.py --tier lexical --gate --threshold 0.94` 记 0 回归；把 `git-workflow-and-versioning`(16.54) 被 `content-strategy`(16.19) 反超的近似平局，按「重锚 baseline run 或收紧触发词」之一消解；关闭后 #40 与 #43 Tracker 行同翻 done。 |

## 票内范围与验收

### T8 (#39) — 三个 commit 批

1. `docs:` 口径修实——README/CLAUDE.md（249→251、252→254、174→176、33→90、9→18、12→20、5→15、孵化包 5→3、`_shared` 清单注记）；两份旧 tickets 文档加「已收口」头注（对应 GitHub #24–#30、#32–#37 标 done）；`docs/reviews/lute-pending-inventory-20261210.md` 置 `status: superseded` 并指向能力图谱总账。前置：用户裁决 Open Question 1（eval/opt 表述降级）。
2. `chore:` 卫生——`layout/benchmarks/` 45 项随机后缀运行快照目录（5 类：`voc-acquisition-route-*` / `voc-authorization-packets-*` / `voc-platform-policy-*` / `voc-source-inventory-*`，入 `.gitignore`）；`data/presets/sources` 三处 `.DS_Store` 从 index 移除；根 `test_tier3_functional.py` 迁入 `tests/`（修 ROOT 基准）；`src/backend/app/models/workspace.py.tmp` 删除；`docs/deployment/` 并入 `docs/deploy/`。`graph-node-map.csv` 的 `SIF`/`SSE` 双行经复核为**合法多图归属**（同一技能同时挂 CBEC 与 ECOMMERCE_OPERATION 图），不再生成，留人工治理裁决，不进本票。
3. `docs(recovery):` QoderWork 回收——执行 `capability-map-and-backlog-20261214.md` §5 清单：逐文件三态（迁入/归档/废弃）；迁移件加 `provenance: qoderwork-copy-20261214`；ADR 保留原编号（0006–0025 与本仓 0001–0005 无冲突）；`task-queue.json` 迁入后并入本 tracker 或转为 review。

**验收**：`gate.py --full` 绿；`git status --porcelain` 仅剩白名单运行态；数字在 README/CLAUDE/registry/生产四处一致。

### T9 (#40)

- 新增：`scripts/build_workflow_skills.py`（含 `--check`）、8 个 `skills/workflow-*`、`layout/benchmarks/workflow-*.yaml` ×8、`sources/sanbao/contract/*`、gate 插入两个步骤（orchestration check、contract snapshot check）。
- 修改：`skills/_shared/market_compiler.py`（kind/presetUrl/expertBundleUrl 字段；类目「工作流编排」）、`scripts/gate.py`、`src/backend/tests/test_market_and_diagnostics.py`（259 断言、编排 item 形状）、`docs/universal-skill-schema.md` 与 `docs/repo-layout.md`（生成型 skill 纪律注册）、`src/frontend` 市场页类目标签。
- 风险处置：`compile_sanbao_market.py --check` 与 registry sync 均需再生成；`route_bench --gate 0.94` 不过则收紧 description 触发词并迭代负例。
- **验收**：双 `--check` 绿；feed 本地重编 259 条全合规；gate 27 项（25+2 新增）绿。

### T10 (#41)

- 依赖用户本机 Sage 0.2.6 操作（添加源、点击安装两步由用户执行；其余判读与文档由 agent 完成）。
- 产出：验收 review 文档（frontmatter `doc_type: review`、模板含步骤/预期/实际/证据路径四列表）、`assets/evidence/` 截图 ≥4、runbook 8 项勾选 + evidence 回写、`README/CLAUDE` 发布口径行。
- **验收**：DoD（ADR-0026）真机送达 + 语义送达两条证据成立；若客户端对未知字段报错 = 立即回滚预留字段（feed 保持纯 V1）并记 ADR-0026 修订。

### T11 (#42)

- 仅文档票。产出 RFC 一篇 + 在 `docs/plans/` 本文件尾部追加「对端提案状态」跟踪行（提案未提交/已提交/被接纳）。
- **验收**：RFC 内每条契约字段可指到对端真实文件/ADR 锚点；不含任何对端仓库写操作承诺。

### T12 (#43)

- **背景（2026-12-14 主线实测）**：#40 把 catalog 从 249 推到 259（+8 `workflow-*` +2 crisis checklist）。`route_bench.py --tier lexical --gate --threshold 0.94` 现记 1 回归：查询 `how should I approach git workflow` 的 top1 从 `git-workflow-and-versioning`(16.538) 翻成 `content-strategy`(16.191)，预期技能仍在 rank2/top3。对照实验：摘掉全部 8 个 `workflow-*` → `GATE PASS hit@1 0.9589`；单独摘 `workflow-content-brand` → 仍 REGRESS。**结论**：这是目录 +10 文档带来的全局 IDF 统计位移，不是某条新编排技能直接抢路由；`hit@1 0.9581` 聚合值远高于 0.94 门槛，被卡的是 `--gate` 的「零回归」严格判据（baseline run `eval/runs/20261207T104713Z-lexical.json` 是 249 时代产物）。
- **裁决点（执行会话二选一或组合，按第一性原理取舍）**：
  1. **重锚 baseline（推荐，最小改动）**：以 259 catalog 跑 `python3 scripts/route_bench.py --tier lexical --out eval/runs/<UTC>Z-lexical.json`，提交为新的 diff 锚点；把 `git-workflow` 翻 rank2 记为「已接受的目录增长副作用」，聚合 hit@1 仍 ≥0.94。须在本票与 #40 Tracker 行注明是「重锚」而非「零回归达成」。
  2. **收紧触发词/去泛化**：给 `workflow-*` 的 `description` 降低 `workflow`/`content` 等高频词的泛化权重，或对 `content-strategy`/`git-workflow-and-versioning` 之一消歧 "workflow" 词重叠 → 改 SoT `presets/workflows.json` + 重跑 `python3 scripts/build_workflow_skills.py` + `layout/scripts/sync_*.py`，**严禁手改生成物**。
- **边界**：不改对端仓库；不为凑绿删除或改写既有 1313 条用例；聚合 `hit@1` 不得低于 0.94；方案 1 不得谎称「零回归」，须记为「baseline 重锚」。
- **验收**：`python3 scripts/gate.py --full` 的 `route-bench-lexical-gate` 绿；随后 #40 与 #43 Tracker 行翻 `done`。

## Tracker

| 票 | 状态 | 备注 |
|---|---|---|
| #39 T8 | 批1/批2 done，批3 取消 | 批1 `e184dfd0`、批2 `e1a06e55`+`f93eea1c` 已合 main，实测坐实（`git status` 净、无 benchmarks 随机目录、`tests/test_tier3_functional.py` 就位、`docs/deployment` 已并入 `docs/deploy`、index 无 `.DS_Store`）。**Open Question 1 已裁决并落地**——CLAUDE.md:43-44 现为 `prompt-level method; no code engine` / `no auto-fix engine`，无需再追问。**批3 QoderWork 回收不可执行**：源目录全盘不存在（`find /Users/pray`、`mdfind -name sage_workflow` 均无命中），且本仓 git 历史从未包含 ADR-0006..0025（`git rev-list --objects --all` 无命中）→ 记为来源缺失，编号保留空洞，不再列为待办。剩余开放项仅「README/CLAUDE/registry/生产四处数字一致」，其中生产侧待 259 发布后复验。 |
| #40 T9 | done | 代码已推 main（`84c29c5e`/`afe1b8e9`/`715c9b31`/`481debf9`）；「route-bench 零回归」验收项随 #43 关闭，此前明确挂着 #43。#43 T12 如已关闭，本行同翻 done。 |
| #41 T10 | open（前置未清） | 真实阻塞**不是** #40（已 done），而是生产 feed 仍停在 251：`/api/market/v1/skills.json` total=251、`kind` 全缺、`workflow-*` 0 条、`catalog_sha256=1cdb5884…`（逐字符等于 commit `2853a26b`），而本地已 259 / `ce581174…`。发布是纯人工动作（SSH 到 81.68.192.59 执行 rsync + `restart backend`，见 `docs/deploy/workflow-sagegogo.md` §更新发布；`_load_compiled_catalog` 带 `lru_cache(maxsize=1)`，不重启不生效），本仓无 CI 部署链路，agent 无法代办。 |
| #42 T11 | 进行中 | 依赖 #39 的部分已满足（批1/批2 落 main），不再挂起。RFC 本体已产出：`docs/product/sanbao-preset-catalog-rfc-v1.md`（166 行，`status: draft`）。票面第二产出见文末「对端提案状态」。RFC 待修项（未在本次收口范围，留 #42 收尾）：§6 章节号重复（L147「本期不做」与 L153「与既有 RFC/ADR 的关联」应为 §6/§7）、§3 payload Schema 根对象重复 `"type": "object"` 键（L65 与 L67，JSON 解析器取后者故语义不变，但作为对外契约样例须去重）。 |
| #43 T12 | done | route-bench 口径统一表述：**249→259 baseline 重锚**，`git-workflow-and-versioning` 降至 rank2，聚合 hit@1 0.9581 ≥ 0.94，对新锚 `20261214T035612Z-lexical.json` FIXED=0 / REGRESS=0。**不得写成「零回归达成」**：对 12-07 旧锚（`20261207T104713Z`，hit@1 0.9589）复算仍记 1 条回归（`git-workflow-and-versioning` / "how should I approach git workflow"），即 #12 的两个裁决选项里只执行了「重锚」、「收紧触发词」未做，如需真闭环须另立一票。 |

## 对端提案状态（#42 T11 第二产出，2026-12-19 建立）

| 项 | 状态 | 依据 |
|---|---|---|
| RFC 落盘（本仓） | 已完成 | `docs/product/sanbao-preset-catalog-rfc-v1.md`，166 行，`status: draft` |
| 提案提交至 `zjgulai/Sanbao` | **未提交** | RFC §6 与尾注明示本期不建对端分支/PR/ADR，等待对端窗口 |
| 对端接纳 | 不适用 | 无 PR/ADR 即无接纳面 |
| 对端窗口判据 | 待观察 | 需对端 ADR-0517 正文出现 `presetUrl`、ADR-0532 正文出现 `stale-preview` 语义（RFC §2.1/§2.2 列的一致性验证锚点） |

> 本段随 #42 状态变更就地更新；提案提交、被接纳或被拒时在此追加一行并注明对端 PR/ADR 编号，不在本仓记录对端仓库写操作承诺。
