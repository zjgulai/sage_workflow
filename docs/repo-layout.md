---
title: 仓库布局与目录定位
doc_type: architecture
module: repository-governance
topic: repo-layout
status: stable
created: 2026-05-31
updated: 2026-12-20
owner: self
source: human+ai
---

# 仓库布局与目录定位（Repo Layout）

> 这是仓库内所有顶层目录的**唯一权威定位说明**。新文件落盘前先对照本表。

## 顶层目录矩阵

| 目录 | 定位 | 准入门槛 | 退出/晋升 |
|------|------|----------|----------|
| `skills/` | **正式 Skill catalog** — 内容层已发布；不自动等于 Agent runtime 已激活；含一类生成型编排 Skill（见下） | 内容发布遵循 Universal Skill Schema；Agent 自动执行另需 contract/policy/eval 门禁；生成型条目由 `--check` 取代人工内容评审 | 不再维护时移到 `archive/`；通过 runtime gate 后进入 Activated 投影；生成型条目从 SoT 与 `NAMING` 移除后重跑生成器，不手工删目录 |
| `workflows_store/` | **Store 工作流包正交编译母厂**（`workflow_pack.v1`，面向远程托管执行）— 独立于 `skills/` 与 `presets/workflows.json`，零计数污染 | 5 文件契约 + 离线 Draft 2020-12 Schema + 净室双层扫描（D04-05 24 规则 + R01–R10）+ V1..V5 闭环门禁通过 | 经 `scripts/compile_store_workflow_pack.py` 剥离 `golden_eval/` 后输出至 `workflows_store/_dist/`，并由 `scripts/verify_store_workflow_pack.py --all --check-dist` 阻断漂移 |
| `under_review_skill/` | **预发布孵化区** — 真实任务连续试跑、迭代描述/示例 | 至少有 SKILL.md；试跑过 ≥ 1 个真实任务 | 满足 README 中的"晋升门槛"后迁入 `skills/` |
| `core_skills_library/` | **战略与方法论资料库** — 见下文细则 | 不作为可路由 Skill | 仅人工查阅；定期归档 |
| `docs/` | **规范与设计文档** — Schema、命名、布局、deprecation 等 | 不放运营产物 | 与代码同 PR 更新 |
| `layout/` | **Skills 治理产物** — CSV 总表、master index、Runtime Registry、routing、sync/validate 脚本 | 权威源可人工小幅修订；生成物禁止手改 | 依次由 `sync_skills.py`、`sync_master_index.py`、`sync_graph_runtime_maps.py`、`sync_runtime_registry.py` 维护 |
| `archive/` | **归档区**（按需创建） — 弃用 Skill 的安全留底 | 见 `docs/skill-deprecation.md` | 不再恢复 |

### 根级契约镜像文件

| 文件 | 定位 | 准入门槛 | 维护 |
|------|------|----------|------|
| `contracts-pin.json` | **Sage-Native-soul 契约的 consumer 只读镜像**（D-68；本仓无契约立法权，正文唯一真源在 soul `docs/contracts/`） | 只能由 `scripts/repin_soul_contracts.py` 生成；soul 树漂移未裁决时拒写 | 校验器 `scripts/check_soul_contracts_pin.py` 无条件进 gate；重打快照须人工裁决并记 acceptance ledger |

### skills/ 生成物边界（生成型编排 Skill）

`skills/workflow-*` ×8 是 `skills/` 下当前唯一的生成物子形态（来源：`docs/adr/ADR-0026-sanbao-two-track-delivery-platform.md` Track A、`docs/plans/sanbao-delivery-v2-tickets.md` T9 `#40`）：由 `scripts/build_workflow_skills.py` 从唯一事实源 `presets/workflows.json` 确定性渲染，`skill_type: workflow-orchestration`，用途是让工作流编排语义以单文件 `SKILL.md` 随 Sanbao feed 送达。

- **生成物**：每个目录只有 `SKILL.md` 与 `.skill-meta/manifest.yaml` 两个文件，均禁止手改。改内容改 SoT；改名/增删需同步生成器内 `NAMING` 映射，再重跑 `python3 scripts/build_workflow_skills.py`。
- **防漂移**：`python3 scripts/build_workflow_skills.py --check` 逐文件比对渲染结果，不一致输出 `drifted:<rel>` 并退出 1。纪律等同下文 `layout/ 生成物边界`。
- **孵化豁免**：该类条目不经 `under_review_skill/` 直接进 `skills/` —— 被评审的是 SoT 与生成器，不是逐字手写的正文。因此下文「文件落盘决策树」里的「通过质量门槛」分支对它们替换为「`--check` 绿 + `validate-skill.py` 无 error」。
- **无执行入口**：不建 `scripts/`，只做编排说明（人设 + 成员技能名引用 + 推进顺序与交接条件），不内联成员正文。形态细节见 `docs/universal-skill-schema.md`「制品类 → workflow / playbook（组合层）」。
- **计数影响**：catalog 251 → 259（feed `kind: workflow` 8 条），Runtime Registry 的 canonical 可执行入口仍 72。派生口径（`layout/skills_structure.csv`、`layout/skills_master_index.yaml`、`layout/skill_runtime_registry.yaml`、`src/backend/app/data/market_catalog.json`）一律由 sync/compile 脚本重生成，不手改。

### workflows_store/ 正交编译母厂边界

`workflows_store/` 是面向 Store 远程托管工作流（`workflow_pack.v1`，`engine_interface_version: "mcp-v1"`）的正交编译母厂，与 `skills/`（259）、`presets/workflows.json`（8 预设）及 `layout/` 派生台账保持完全隔离：

- **目录结构**：`_schemas/` 存放离线 Draft 2020-12 元模型与保留 slug 互斥锁（`store_852_reserved_slugs.json`），D04-05 24 规则只读镜像统一复用仓内唯一规范镜像 `layout/soul_seller_sanitization_rules.v1.json`（由 `scripts/sync_seller_sanitization_rules.py --check` 对齐 `contracts-pin.json`，不在 `_schemas/` 双写副本）；`_shared/` 存放离线校验、净室扫描、交付视图守卫与 GT 确定性冒烟执行器；每个 `<slug>/` 目录包含 5 个声明式 JSON 源文件（`meta.json`、`workflow_ir.json`、`input.schema.json`、`output.schema.json`、`view_template.json`）及仅限仓内评测的 `golden_eval/`。
- **编译剥离与防漂移**：`scripts/compile_store_workflow_pack.py` 将 5 文件净室包确定性编译到 `workflows_store/_dist/<slug>/` 并生成 `manifest.json`，**物理剥离 `golden_eval/` 与任何多余文件**；`_dist/` 禁止手改，由 `scripts/verify_store_workflow_pack.py --all --check-dist` 在 `scripts/gate.py` 中无条件校验 V1..V5 门禁与字节级一致性。
- **Slug 互斥锁**：任何新工作流 `slug`（`<= 40` 字符）不得与 Store 852 技能、本地 `skills/`、8 个旧版 Store 工作流、8 个本地预设工作流或显式缺口保留项冲突。

## core_skills_library/ 细则

该目录历史上是大杂烩，需要分级整理：

### 应保留并明确命名

| 子目录 | 当前内容 | 建议定位 |
|--------|----------|----------|
| `core_skills_library/市场调研与分析库/` | company-research、competitive-landscape-analysis、cross-border-product-selection、review analysis 样本 | **外部参考 Skill** — 本轮萃取已完成，保留为来源证据 |
| `core_skills_library/算法模型库/` | GBDT 等算法原理 | **方法论参考** — 已萃取到 `skills/da-ecommerce-ml-modeling-advisor/`，原文保留为 reference |
| `core_skills_library/agent-skill-designer/` | 另一套 skill 设计工具 | **方法论参考** — 已拆分合并到 `lute-skills-creator` 与 `lute-skills-eval` |
| `core_skills_library/graph-testing/` | 已迁出到 `layout/graph-testing/` | **测试报告** — 作为 Skills 治理产物由 `layout/` 承载 |

### 应迁出（运营/数据噪声）

下列文件**不应**留在 core_skills_library/，建议迁移：

| 文件/模式 | 现位置 | 建议去向 |
|----------|--------|----------|
| `跨境电商_Claude_Skills_*战略摘要*.md` / `*日报*.md` | core_skills_library/ 根 | `archive/strategy-notes/` 或仓库外部 wiki |
| `MOMCOZY-*.md` / `skills-momcozy-*.csv` | core_skills_library/ 根 | 虚拟测试夹具已迁到 `tests/fixtures/momcozy/`；历史 inventory/dashboard 已归档到 `archive/snapshots/` |
| `TabAI会话_*.md` | core_skills_library/ 根 | 删除或外部记录工具 |
| `under_opt_skills/` | core_skills_library/ 下 | 已核对无 tracked 文件；统一使用顶层 `under_review_skill/` |
| `*.DS_Store` | 多处 | 已加入 `.gitignore`；当前无 tracked 或本地残留 |

### under_opt_skills/ 与 under_review_skill/ 合并

仓库历史上出现过**两个孵化区**，定位重复：

- `under_review_skill/`：明确文档，列出晋升门槛 ✅
- `core_skills_library/under_opt_skills/`：已核对无 tracked 文件，若本地残留空目录，不进入 Git

**结论**：统一只用 `under_review_skill/`，不再向 `core_skills_library/under_opt_skills/` 写入内容。

## 私有上下文与公开 Skill 解耦原则

部分 `cbec-*` Skill 硬编码了 Momcozy / Elvie / Willow / Medela 等品牌信息——这是**私有上下文**，不应固化在通用 Skill 中。

### 拆分原则

| 内容类型 | 应放位置 |
|----------|----------|
| 通用方法论（决策框架、心理说服链、Schema 写法） | `skills/{name}/SKILL.md` |
| 行业洞察（母婴品类共性、跨境电商规律） | `skills/{name}/references/industry-context.md` |
| 私有上下文（品牌名、竞品名单、内部 SOP、目标人群） | `skills/{name}/references/business-context.md`（团队内）或 `private/{org}/`（git-ignored） |

详见 `docs/skill-deprecation.md` 第 5 节与即将提供的"私有上下文解耦示范"（`cbec-amazon-listing-expert` 改造）。

## 文件落盘决策树

```
新增内容 → 是 Store 工作流包（workflow_pack.v1 5 文件 + golden_eval）？
            ├─ 是 → workflows_store/<slug>/（经 compile/verify 产出至 workflows_store/_dist/）
            └─ 否 → 是 Skill 本体（SKILL.md + 配套资源）？
                    ├─ 是 → 通过质量门槛？
                    │       ├─ 是 → skills/
                    │       └─ 否 → under_review_skill/
                    └─ 否 → 是规范/设计文档？
                            ├─ 是 → docs/
                            └─ 否 → 是治理产物（CSV / index / routing）？
                                    ├─ 是 → layout/
                                    └─ 否 → 是运营笔记 / 私有数据？
                                            └─ 不应入主仓库；放 archive/ 或 git-ignored
```

## layout/ 生成物边界

- `layout/skill_runtime_registry.yaml`：由 `layout/scripts/sync_runtime_registry.py` 生成。
- `layout/discovery_contexts.yaml`：人工维护的 interaction-context discovery policy；只决定澄清或 Candidate 路由，不授予执行权限。
- `layout/graph-testing/graph-edge-map-normalized.csv`：由 `layout/scripts/sync_graph_runtime_maps.py` 根据原始 edge map 生成。
- `layout/graph-testing/graph-node-map.csv`：graph membership overlay；同步器只做显式 alias 归一化和 inventory 覆盖，失活/重复引用直接阻断，未明确归属进入 `CATALOG_UNASSIGNED`，不推测依赖边。
- 修改 Skill identity、classification、graph 或 runtime 声明后，运行 `layout/scripts/validate_graph_consistency.py` 与 `layout/scripts/tests/` 回归测试。

## 待执行的清理项

- [x] 把 `core_skills_library/` 根下剩余非索引文档分类（Reddit 工作流和集成算法说明已纳入萃取矩阵，保留为 reference 来源证据）
- [x] 合并 `core_skills_library/under_opt_skills/` 与 `under_review_skill/`（无 tracked 内容，统一使用 `under_review_skill/`）
- [x] 评估 `core_skills_library/市场调研与分析库/` 下核心 Skill，决定晋升或合并
- [x] 评估 `core_skills_library/agent-skill-designer/` 与 `lute-skills-creator` / `lute-skills-eval` 的合并边界
- [x] 把 `.DS_Store` 加入 `.gitignore` 并全量清理（当前无 tracked 或本地残留）
- [x] 把 `core_skills_library/graph-testing/` 迁到 `layout/graph-testing/`
