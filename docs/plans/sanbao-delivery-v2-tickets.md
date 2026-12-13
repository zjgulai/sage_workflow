---
title: Sanbao 输送平台 V2 — 垂直切片 Tickets（T8–T11）
doc_type: plan
module: lifecycle
topic: sanbao-delivery-v2-tickets
status: active
created: 2026-12-14
updated: 2026-12-14
owner: self
source: ADR-0026
---

# Sanbao 输送平台 V2 — Tracer-Bullet Tickets

> 上游架构：`docs/adr/ADR-0026-sanbao-two-track-delivery-platform.md`
> 上游规格：`docs/product/sanbao-delivery-platform-v2.md`（GitHub Spec #38）
> 编号接续：前代 #31–#37 已收口；本计划占用 **#39–#42**。
> 门禁惯例：每票收口跑 `python3 scripts/gate.py --full`；P0 只合 main；P0+P1（本计划 T8–T10）全闭环才执行发布与真机验收后的口径回写。

## 依赖拓扑（Blocking DAG）

```text
T8 (#39) P0 机械修实（口径/卫生/对账/QoderWork 回收）
 └──▶ T9 (#40) 编排编译器 + feed 扩展 + 契约快照 + 路由零回归
       └──▶ T10 (#41) Sage 真机送达验收 + 发布证据回写
                    │
T11 (#42) 协议 RFC ─┘（T11 仅依赖 T8，可与 T9/T10 并行；不阻塞发布）
```

## Ticket 清单

| 编号 | Issue | 标题 | Blocked by | 端到端用户可见交付 |
|---|---|---|---|---|
| **T8** | `#39` | P0 事实同步与工作树卫生 | None | README/CLAUDE/权威待办与仓库实测一致（251/254/176/90/18/20/15/3）；工作树无未跟踪噪声；QoderWork 副本有效文档回收归档；旧 tracker（#24–#37）收口标 done。 |
| **T9** | `#40` | 工作流编排 skill 导出器 + feed 向后兼容 + 对端契约快照 | `#39` (T8) | `skills/workflow-*` ×8 由 `build_workflow_skills.py --check` 生成并进 gate；生产 feed `total=259`、编排条目带 `kind/presetUrl/expertBundleUrl`；`sources/sanbao/contract/` 快照校验 78 条桥接别名；route-bench 8 新分片零回归。 |
| **T10** | `#41` | Sanbao 真机送达验收与发布证据回写 | `#40` (T9) | 真实 Sage 0.2.6 添加本站源，搜索/预览/安装 `workflow-market-selection` 等 ≥2 条并 `watch` 热发现成功；`docs/reviews/sanbao-real-device-delivery-202612xx.md` + `assets/evidence/` 落盘；`docs/deploy/workflow-sagegogo.md` 验收 8 项勾选并补 evidence 段。 |
| **T11** | `#42` | `sanbao-preset-catalog-v1` 协议 RFC 落盘 | `#39` (T8) | `docs/product/sanbao-preset-catalog-rfc-v1.md` 完成（payload 契约 JSON Schema、与对端 ADR-0517/0532 对齐、迁移分阶段、失败语义），可直接作为对端 ADR 提案材料；不建对端分支。 |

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

## Tracker

| 票 | 状态 | 备注 |
|---|---|---|
| #39 T8 | open | 批 1 前需用户裁决 Open Question 1；批 3 需用户执行回收操作 |
| #40 T9 | open | blocked by #39 |
| #41 T10 | open | blocked by #40；需用户在场操作 |
| #42 T11 | open | blocked by #39（弱依赖，可提前起草） |
