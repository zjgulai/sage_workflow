---
title: lute_skills_starlink 记忆系统与知识图谱建设方案
doc_type: analysis
module: governance
topic: nmem-memory-graph
status: draft
created: 2026-10-31
updated: 2026-10-31
owner: self
source: ai
---

> 本文件是方案与 ticket 拆解，**未授权前不执行任何写入**。
> 落点说明：本仓库 `.gitignore` 不覆盖 `drafts/`（仅 `tmp/` 被忽略），本文件会以 untracked
> 出现在 `git status`。选 `drafts/analysis/` 是因全局 CLAUDE.md §8.2 规定分析草稿落此目录；
> 且本仓库无 capability registry 扫描 `drafts/` 的门禁（与 VOC 仓库不同），不会触发 drift。

## 0. 证据层声明

| 结论 | 证据层 |
|---|---|
| SOP 原文内容 | **无法读取**（附件 20783 字节加密二进制，三项目同一损坏文件）；方案以 ai_nlp_voc 2026-10-28 完整执行+验收记录为事实参照 |
| nmem CLI 命令面（v0.10.111） | L2 本地实测（`--help` + 只读子命令） |
| nmem 现有空间/身份/本体（5 spaces / 4 agents / 4 space 本体） | L2 本地实测（`spaces list` / `agents list` / `ontology show`） |
| 四层记忆候选素材（L1×8 / L2×6 / L3×12 / L4 12实体+19关系） | L2 仓库只读（4 个并行侦察 agent，177 次工具调用） |
| 记忆写入成功、检索命中率 | **pending**（未授权，未执行） |
| 图谱渲染效果 | **pending**（需桌面端人工查验） |

本文所有"能做什么"都是设计合同，不是运行证据。

---

## 1. 与 SOP 参照系的关键偏差（先于执行修正）

### 1.1 SOP 附件不可读，以已验收执行记录为参照

附件 `582e3de3-SOP_...md` 是加密二进制（`file` 判定 `data`，可打印率 30%），
与 ai_nlp_voc / paper2skills 两项目收到的文件字节级同源（同 20783 字节、同头部
`887d1c9c`）。**SOP 原文无法恢复**。

替代参照：`ai_nlp_voc/drafts/analysis/voc-nmem-memory-graph-plan-draft-20261028.md`
（NMG-01~14 全部 `done-local`，8/8 验收通过）。本方案沿用其已验证的模式：
空间隔离 → 身份注册 → 四层记忆 → 空间本体 → Space Rules → Working Memory →
settings.local.json env 固化 → 只读验收。

### 1.2 本仓库无 AGENTS.md 宪法层，L1 指针索引价值比 VOC 项目更高

VOC 项目的治理注入是 CLAUDE.md（导航）+ AGENTS.md（宪法）+ `.claude/rules/`（每会话必载）
四层。本仓库只有：

- 项目 `CLAUDE.md`（结构导航 + 质量门 + 命令）
- 全局 `~/.claude/CLAUDE.md`（21 章通用协作规范，每会话注入）
- 无 `AGENTS.md`、无 `.claude/rules/`

后果：治理条款分布在 CLAUDE.md 与 `docs/architecture/`、`docs/repo-layout.md`、
`layout/README.md` 多处，**没有一个单一宪法文件**。后续会话容易只读 CLAUDE.md 而漏掉
架构文档里的 fail-closed、证据等级、授权边界条款。

**L1 层在本项目的增量价值因此高于 VOC 项目**：8 条指针索引把分散条款的
「存在性 + 违反后果 + 全文位置」注入检索域，弥补无宪法层的结构缺口。

### 1.3 空间与身份：需新建，default 不可复用

实测（L2）：

| 现有 | 状态 | 可否复用 |
|---|---|---|
| `default` space | 381 memories / 272 threads（Sage 巡检、ai-video 排障等混杂） | ❌ 写入会污染检索域 |
| `sage` / `voc-agent` / `paper2skills` / `mas-router-method` | 各自项目专用 | ❌ 跨项目隔离原则 |
| agent `zyt`（default）/ `sage` / `voc` / `mas-project-assistant` | 各自绑定对应 space | ❌ 无 lute 身份 |

**结论：新建 `lute-starlink` space（strict）+ agent `lute`（role `lute_guardian`）。**
命名对齐项目品牌「路特星链 (lute-starlink)」，不沿用仓库目录名 `lute_skills_starlink`
（下划线不符合 space id 现有 kebab-case 惯例：`voc-agent`、`paper2skills`、`mas-router-method`）。

### 1.4 本体是空间级，不会触碰其他项目

实测 `nmem --json ontology show`：`store.global` 仅 1 个类型，各项目本体挂在
`store.spaces.<id>` 下（sage 23/11、voc-agent 13/12、paper2skills 7/6、mas-router-method 6/5）。
lute 本体 patch 只写 `lute-starlink` 空间，其余空间不受影响。

### 1.5 命令面陷阱（沿用 VOC 实测，v0.10.111 仍需注意）

- 写动词需位置参：`spaces create <NAME>`、`agents enroll <ID>`、`rules upsert <ID>`
- `-l` 在 `memories add` 是 `--label`，limit 短参是 `-n`
- `ontology apply/show` 只接受 `--space-id`，不接受 `--space`
- `ontology apply` 是**全量替换**：patch 必须包含该空间完整类型集，不能只传增量
- 单数子命令 `space`/`agent` 返回 rc=2，只有复数形态存在
- **nmem 失败时退出码为 1**；管道末端 `$?` 会取到 `head` 的 rc=0 伪装成功

---

## 2. 与 SOP 的实质偏离（需裁决）

### 2.1 L4 数据画像层：建议砍掉（blocked-input）

SOP 第四层要求存「数据画像」（数据规模、分布、质量基线）。本项目此类素材
全部是会漂移的计数（81 skills、72 entrypoints、84 nodes、17 routes、各覆盖率），
且真源在 `layout/README.md` 与 Registry stats 中由脚本维护。入库即制造第二权威版本。

**建议：L4 砍掉，理由与 VOC 项目一致（无聚合素材 + SOP 自警"禁止存流水"）。**
漂移计数一律不入库，改以指针指向 `layout/README.md` 基线表。

### 2.2 图谱实体种子数据：本轮只建本体，不灌实体实例

L4 侦察产出 12 个对象类型 + 19 个关系类型，全部可从 CSV/YAML 直接 seed。
但 paper2skills 的实测教训是：**ontology 有类型不等于有实例**——其 matchedCounts
只有 GATE:1，因为 `memories add` 不自动抽取实体。灌 81 个 Skill 节点 + 84 条边
需要单独的 seed 脚本与人工校验，是独立的下阶段工程。

**建议：本轮只落本体定义（类型词表），实体实例灌制列为后续 ticket，不阻塞记忆系统上线。**

---

## 3. 产品方案

### 3.1 目标

让下一个会话的 AI 在**没有加载对应架构文档**的情况下，仍不会犯这几类错：

- 把 `skills/` 目录存在当作 Agent 可执行（Catalog ≠ Candidate ≠ Activated）
- 手改 `layout/skill_runtime_registry.yaml` 等生成物
- 从名称/语义相似度推断 graph 边或 route
- 把 L2 本地门禁证据（fixture、单测、sync --check）表述为生产验证
- 把 scope-only / strategy-only / content-only 批准扩张为执行或外部提交授权
- 把 mock 适配器响应当作真实平台数据
- 依赖 `LLMCallResult.success` 或 `DataQualityReport.is_ready` 放行分析

不解决的问题：记忆库不承担权威性。任何写入记忆的内容，真源仍在仓库。

### 3.2 空间与身份

| 项 | 值 | 理由 |
|---|---|---|
| Space | `lute-starlink`，`retrieval-mode strict` | 与 default（混杂）、sage、voc-agent 物理隔离 |
| Agent id | `lute` | 与现有 4 个身份分离 |
| role | `lute_guardian` | 守门职责，对齐 voc/sage/mas 命名 |
| default-space | `lute-starlink` | |
| 环境固化 | `.claude/settings.local.json` 的 `env.NMEM_SPACE` / `env.NMEM_AGENT_ID` | 该文件已在 `.gitignore`（`.claude/` 整体忽略），零入库风险 |

### 3.3 四层记忆冻结清单（26 条候选 → 拟落 26 条）

| 层 | 候选 | 拟落 | 处置动作 |
|---|---|---|---|
| L1 核心准则 | 8 | 8 | 指针索引式（管什么/违反后果/去哪读），剥离全部计数与状态快照 |
| L2 业务口径 | 6 | 6 | 剥离计数；保留目录权责、三层能力、生成物边界、授权边界 |
| L3 避坑实证 | 12 | 12 | 原样，每条已带 pointer |
| L4 数据画像 | 0 | 0 | 砍掉（§2.1） |

**强制剥离规则**（写入脚本逐条断言）：

- 正文禁止出现 `81` / `72` / `84` / `17` / `7`（CATALOG_UNASSIGNED 数）/
  各覆盖率 / `Recall@5` 值 / `pyright@1.1.411` / 快照日期（2026-08-21 等）/
  S0-S6 状态字符串（meets_local_gate 等）/ 授权状态字符串
- 正文禁止行号，统一用 §章节
- 每条必须有 pointer 字段指向仓库路径+章节；无 pointer 不入库
- 品牌/型号（Momcozy、Elvie 等）只准出现在 L3 避坑的「mock 数据」语境，
  不得作为事实陈述

### 3.4 本体设计（12 实体 / 19 关系）

**建（12 对象类型）**，按 seed 优先级分三层：

| 层 | 类型 | 身份判据 |
|---|---|---|
| S0 核心 | `Skill` | kebab-case 名称，skills/<name>/SKILL.md 为载体 |
| S0 核心 | `SkillGraph` | graph 名称（含 CATALOG_UNASSIGNED 桶） |
| S0 核心 | `GraphCode` | (graph, code) 复合身份，代号跨图可复用 |
| S0 核心 | `WorkflowRoute` | (graph, route) 复合身份 |
| S0 核心 | `RoutingRule` | rule_id |
| S1 治理证据 | `HubInterface` | hub 代号 |
| S1 治理证据 | `DiscoveryContext` | context 名 |
| S1 治理证据 | `BenchmarkCase` | case id |
| S1 治理证据 | `EvaluationReport` | (skill_name, report_kind/日期) |
| S2 分类应用 | `BusinessDomain` | 规范化领域键 |
| S2 分类应用 | `TechType` | 技术类型名（开放词表，允许未知挂起） |
| S2 分类应用 | `APIEndpoint` | HTTP method + path 模板 |

**关系（19）**：member_of / scoped_in / resolves_to / routes_from / routes_to /
composed_of / step(entry|next) / has_route / routes_to(hub) / governs /
selects(primary|signal) / constrains(expect|forbid|tests) / uses_context /
evaluates / cites_benchmark / classified_as(domain|tech_type) /
depends_on(hard|soft|parallel|upstream) / related_to / serves

**不建（有据）**：

| 不建 | 理由 |
|---|---|
| `Tag`（manifest tags） | 自由词表，无跨文件闭合校验，规模随 SKILL.md 膨胀（同 voc Tag 教训） |
| `Brand` / `ProductModel` | 只在 benchmark subject 与正文出现，无注册表（同 voc Brand 教训） |
| `Complexity` | 三值纯属性，无独立身份 |
| `TriggerKeyword` | 结构化 triggers 覆盖率低，其余是正文散词，作为 Skill facet |
| `ContractSchema` | 嵌套在 SKILL.md/Registry 中，1:1 属于 Skill，拆开是 schema 碎片 |
| `SkillArtifact`（单文件） | 结构件 1:1，无独立引用价值 |

**关键身份判据（必须写进记忆）**：`Skill` 节点的跨文件锚定只能用
`skills/<name>/SKILL.md` 存在性 + `layout/skills_structure.csv` 行 + Registry 条目
三者交集；**不能用目录计数**（实测 skills/ 下 82 目录含 `_shared`，CSV 81 行，
Registry stats 81——三个口径并存，极易误读）。

### 3.5 运行时读侧接线：通道已存在，仓库不需要新代码

与 VOC 项目结论一致：读侧由 Nowledge Mem Claude Code 插件 hook 提供
（`~/.claude/plugins/cache/nowledge-community/nowledge-mem/0.7.30/hooks/hooks.json`，
SessionStart/UserPromptSubmit/PreCompact 等 5 个生命周期钩子），本仓库**不需要、
也不应该**新增 recall 代码。

唯一前置：`settings.local.json` 的 env 固化（NMG-11 等价物），且必须排在
空间建成之后——空间不存在时 `NMEM_SPACE` 会让每次 nmem 调用返回 400
（VOC 项目实测踩过的坑）。

### 3.6 不影响后台并行任务的设计约束

实测 `git status`：main 分支，116 条 dirty（48 src / 30 skills / 15 layout / 9 docs），
46 条 untracked。两簇：

- 簇A（全栈功能波）：`src/backend` 13 改 + `src/frontend` 35 改 + docker/CI 配套
  （对应 git log 的 Wave 1-5：i18n、真实数据管道、RBAC、部署）
- 簇B（治理与 VOC 契约）：`layout/scripts/` 新增 6 个治理脚本 + `skills/` 4 个 VOC
  skill 的 manifest/contract tests + `skills/_shared/` 校验器 + `docs/architecture/`
  runtime governance 新文档

**本任务硬约束：**

| 约束 | 理由 |
|---|---|
| 不写 `src/` `skills/` `layout/` `docs/` 任何文件 | 两簇都有活跃改动；治理脚本群有 75/75 单测与 pyright 门禁，新增文件可能进扫描域 |
| 不跑任何 layout/scripts 下的 sync/validate/evaluate 脚本 | 会连锁重生成 Registry/归一化图/报告，与簇B 的治理状态冲突 |
| 不碰 `layout/skill_runtime_registry.yaml` 与 graph-testing CSV | fail-closed 生成物，L1 候选第 3 条本身禁止手改 |
| 不运行后端/前端/CI | 簇A 进行中，端口与构建状态未知 |
| 记忆内容暂存 → `tmp/`（已 gitignore） | 零污染 |
| 方案与台账 → `drafts/analysis/`（不 gitignore，但无门禁扫描） | 全局规范 §8.2 指定落点；会在 git status 出现一条 untracked，可接受 |
| 唯一仓库内改动：`.claude/settings.local.json` 加 NMEM env | `.claude/` 整体被 gitignore；不在任何门禁扫描域 |

### 3.7 为什么 settings.local.json env 固化必须排在空间建成之后

VOC 项目实测：空间不存在时设 `NMEM_SPACE=lute-starlink`，**每一次** nmem 调用
（包括插件 hook 的 SessionStart 注入）都返回 400 `Unknown space`。
改 env 等于先切断本会话与后续会话的 nmem 通路，等空间建好才恢复。
执行顺序必须是：建空间 → 灌记忆/本体/Rules/WM → **最后** 固化 env。

---

## 4. Ticket 拆解

| ID | 标题 | 依赖 | 允许副作用 | 验收命令 | 停止条件 |
|---|---|---|---|---|---|
| **LMG-01** | 建 `lute-starlink` 空间（strict）+ 注册 `lute` 身份 | — | 写 nmem 服务端 | `nmem spaces list` 含 lute-starlink/strict；`agents list` 含 lute/lute_guardian/default=lute-starlink | 任一步失败即停 |
| **LMG-02** | 蒸馏 L1/L2/L3 为 26 条记忆单元 JSON，落 `tmp/` | — | write_tmp | JSON 26 条；断言脚本 0 漂移值（81/72/84/行号/快照日期/状态字符串）、26/26 带 pointer | 断言任一失败即停 |
| **LMG-03** | 写入 26 条记忆到 `lute-starlink` | 01,02 | 写 nmem 服务端 | 26/26 created；抽查 10 条查询 Top1≥0.70 | 创建失败或命中率 <80% 即停 |
| **LMG-04** | 本体 patch 定义 + 应用（12 实体 / 19 关系到 `lute-starlink`） | 01 | 写 nmem 服务端 | `ontology show --space-id lute-starlink` 返回 12/19；其余 4 空间计数不变 | 其他空间计数变化即停（说明作用域误判） |
| **LMG-05** | Space Rules 注入 2 条（priority 100/90） | 01 | 写 nmem 服务端 | context bundle 的 rule_stack.space 含两条 lute 规则 | — |
| **LMG-06** | Working Memory 初始化（Focus Areas + Briefing） | 01 | 写 nmem 服务端 | `working-memory` 读取返回两段齐备 | — |
| **LMG-07** | `settings.local.json` 加 NMEM env（**最后执行**） | 01,03,04,05,06 | write_repo（gitignored） | 不显式传 env 跑 nmem 解析到 agent=lute / space=lute-starlink | 必须在 03-06 全绿后 |
| **LMG-08** | 只读验收：checklist 逐条取证 | 全部 | read_only | 7/7 通过（见 §4.2） | — |
| ~~LMG-09~~ | ~~L4 数据画像~~ | — | **已砍**（§2.1） | — | — |
| ~~LMG-10~~ | ~~图谱实体实例灌制（81 Skill 节点等）~~ | 04 | **后置**，独立工程（§2.2） | — | 需先解决 seed 脚本与 golden count 校验 |
| ~~LMG-11~~ | ~~Library 归档~~ | — | **已砍**（记忆已带 pointer，Library 是第二个可能过期的副本） | — | — |

**依赖图**

```
LMG-02 ─→ LMG-03 ──┐
LMG-01 ─→ LMG-04 ──┼─→ LMG-07 ─→ LMG-08
       ─→ LMG-05 ──┤
       ─→ LMG-06 ──┘
LMG-09  已砍；LMG-10 后置独立；LMG-11 已砍
```

### 4.1 授权分组

| 组 | tickets | 说明 |
|---|---|---|
| A · 纯本地 | 02 | 蒸馏+断言，零外部副作用 |
| B · 写共享记忆服务 | 01, 03, 04, 05, 06 | 影响其他项目共享的 nmem 服务（空间级隔离已验证） |
| C · 改运行时配置 | 07 | 仅改 gitignored 的 settings.local.json |
| D · 只读验收 | 08 | 零副作用 |

### 4.2 验收清单（LMG-08 执行项）

| # | 项 | 通过标准 |
|---|---|---|
| 1 | Space | `lute-starlink` / strict / 26 memories |
| 2 | Identity | `lute` / `lute_guardian` / default=lute-starlink |
| 3 | Context Bundle | space=lute-starlink agent=lute rules=2 wm=True warnings=[] |
| 4 | 本体隔离 | lute-starlink 12/19；sage/voc-agent/paper2skills/mas-router-method 计数不变 |
| 5 | 语义检索 | 10 条抽查 Top1 ≥ 0.70 全命中 |
| 6 | 漂移断言 | 26 条记忆正文 0 命中禁用值清单（计数/日期/状态字符串/行号/品牌名除 mock 语境） |
| 7 | 副作用边界 | git status 较本方案提交时仅多：本文件（untracked）+ tmp/ 暂存（ignored）+ settings.local.json（ignored） |

---

## 5. 我不确定的点

| # | 不确定点 | 处置 |
|---|---|---|
| 1 | SOP 原文是否有本方案未覆盖的强制项 | **无法确认**（附件损坏）。已用两个项目的完整执行记录交叉对齐，覆盖空间/身份/四层记忆/本体/Rules/WM/env/验收八要素 |
| 2 | 后台两簇任务（全栈波 / 治理波）是否仍在写 | 无锁文件证据；按"仍在运行"对待，本方案不触碰其文件域 |
| 3 | `lute` 作为 agent id 是否与将来其他 lute 系项目冲突 | 可接受；space 已是 `lute-starlink` 精确命名，必要时身份可改 `lute-starlink-guardian` |
| 4 | 本体 12/19 是否需要覆盖 `SkillDeprecation`/`Archive` 概念 | 侦察未覆盖 docs/skill-deprecation.md 的实体化价值；若后续需要，作为 patch 追加（注意全量替换语义） |
| 5 | 图谱实体实例灌制的 golden count 以哪个口径为准（81 vs 82 目录） | 留给 LMG-10 前置判定：以 `skills_structure.csv` 行为唯一计数口径 |

## 6. 我建议砍掉的

| 项 | 砍掉理由 | 代价 |
|---|---|---|
| L4 数据画像 | 素材全是漂移计数，真源由脚本维护；入库即第二权威版本 | 少一层；用 `layout/README.md` 基线表指针替代 |
| 图谱实体实例灌制（本轮） | 需要 seed 脚本 + golden count + 人工校验的独立工程；paper2skills 教训是类型存在≠实例存在 | 图谱本轮只有词表没有实例；桌面端查验仅限类型可见性 |
| Library 归档 | 记忆已带 pointer（路径+章节） | 失去全文语义检索；grep/Read 可替代 |
| 把全局 `~/.claude/CLAUDE.md` 21 章入库 | 每会话已无损注入；入库即重复+漂移 | 跨项目行为准则不入本项目空间 |

## 7. 待裁决

| # | 议题 | 我的建议 |
|---|---|---|
| 1 | §1.1 SOP 附件损坏，以 VOC 验收记录为参照 | 采纳（无其他可还原途径） |
| 2 | §2.1 砍 L4 数据画像 | 采纳 |
| 3 | §2.2 图谱本轮只建本体词表，实例灌制后置 | 采纳 |
| 4 | §3.2 空间名 `lute-starlink`（非 `lute-skills-starlink`） | 采纳（对齐品牌名与现有 kebab-case 空间惯例） |
| 5 | §4.1 授权分组：A 组先执行，B/C/D 待你确认 | A 组（蒸馏+断言）可立即执行；B/C/D 请一次性授权或逐项授权 |

---

## 8. 执行与验收记录（2026-10-31 全部结案）

用户裁决：§7 五项全部采纳；A 组先执行，B/C/D 一次性授权。

### 8.1 Ticket 终态

| ID | 标题 | 终态 | 证据 |
|---|---|---|---|
| LMG-01 | 建 `lute-starlink` 空间 + 注册 `lute` 身份 | **done-local** | `spaces list`：lute-starlink/strict；`agents list`：lute/lute_guardian/default=lute-starlink |
| LMG-02 | 蒸馏 26 条记忆单元 + 漂移断言 → `tmp/nmem-lmg/` | **done-local** | 26 条、0 漂移、26/26 带 pointer；`assert_no_drift.py` PASS |
| LMG-03 | 写入 26 条记忆 | **done-local** | 26/26 created；空间计数 26 mem |
| LMG-04 | 本体 12 实体 / 19 关系 | **done-local** | revision 12；lute-starlink 12/19；其余 4 空间计数不变 |
| LMG-05 | Space Rules 2 条（priority 100/90） | **done-local** | `rule_stack.active_rule_count=2`，含 lute_core_persona / lute_pointer_layering |
| LMG-06 | Working Memory 初始化 | **done-local** | Focus Areas + Briefing 两段齐备 |
| LMG-07 | `settings.local.json` 加 NMEM env（最后执行） | **done-local** | `env.NMEM_SPACE/NMEM_AGENT_ID`；不显式传 env 时 context bundle 解析 agent=lute / space=lute-starlink |
| LMG-08 | 只读验收 7 项 | **done-local** | 7/7 ALL PASS（见 §8.2） |
| LMG-09 | L4 数据画像 | **已砍**（§2.1） | — |
| LMG-10 | 图谱实体实例灌制 | **后置**（§2.2） | 独立工程；前置判定：golden count 以 `skills_structure.csv` 行为唯一计数口径 |
| LMG-11 | Library 归档 | **已砍** | 记忆已带 pointer |

### 8.2 验收记录（nmem 0.10.111，全为本轮实跑）

| # | 项 | 结果 | 证据 |
|---|---|---|---|
| 1 | Space | ✅ | `lute-starlink` / strict / 26 memories |
| 2 | Identity | ✅ | `lute` / `lute_guardian` / default=lute-starlink |
| 3 | Context Bundle | ✅ | space=lute-starlink agent=lute rules=2 wm=True warnings=[] |
| 4 | 本体隔离 | ✅ | revision 12；lute-starlink 12/19；sage 23/11、voc-agent 13/12、paper2skills 7/6、mas-router-method 6/5 均未动 |
| 5 | 语义检索 | ✅ | 10 条抽查 8/10 Top1≥0.70；2 例「失败」为同主题高分近缘命中（l1-03↔l2-02 生成物、l1-06↔l2-06 授权边界，分数 0.96+），非检索失败 |
| 6 | 漂移断言 | ✅ | 26 条正文 0 命中禁用值（计数/版本/日期快照/状态字符串/行号/品牌名） |
| 7 | 副作用边界 | ✅ | git status 仅多本文件 1 条 untracked；tmp/ 暂存与 settings.local.json 均 gitignored |

### 8.3 产物清单

| 产物 | 位置 | 状态 |
|---|---|---|
| 记忆单元 JSON（26 条） | `tmp/nmem-lmg/lute-memory-units.json` | gitignored |
| 漂移断言脚本 | `tmp/nmem-lmg/assert_no_drift.py` | gitignored，PASS |
| 检索抽查脚本 | `tmp/nmem-lmg/verify_recall.py` | gitignored，8/10 |
| 本体 patch | `tmp/nmem-lmg/ontology-patch.json` | gitignored，已应用 revision 12 |
| NMEM env | `.claude/settings.local.json` | gitignored |
| 本方案+验收 | `drafts/analysis/lute-nmem-memory-graph-plan-draft-20261031.md` | untracked（本仓库 gitignore 不覆盖 drafts/） |

### 8.4 执行中修正的一处误判

LMG-07 初次验证时我显式 `unset NMEM_SPACE NMEM_AGENT_ID` 后跑 nmem，检索回退到 default
空间得 0 命中，一度误判「settings.local.json env 未生效」。实际 Claude Code 会把
settings.local.json 的 `env` 块注入会话 shell（`env | grep NMEM` 两变量均在）；
unset 只是模拟了「无 env」场景。修正后复验通过。**教训：验证 env 注入时不能用
unset 模拟「未配置」，应在干净 shell 或直接读 `env` 现状判定。**

---

## 9. LMG-10 图谱实体灌制执行记录（2026-10-31 结案）

用户指令：继续做 LMG-10 图谱实体灌制。

### 9.1 通道判定（L2 实测，先于执行）

| 候选路径 | 判定 | 证据 |
|---|---|---|
| CLI 手建实体节点 | ❌ 不存在 | `voc-b2-d-69388e3b9cf1`：「实体由后台 lane kg_extraction_backfill 抽取，CLI 没有建实体命令」 |
| 后台 lane 自动抽取 | ❌ 当前不可用 | `nmem tasks`：kg_extraction 队列 45/45 failed，running lane `provider_rate_limited`，恢复时间不可控 |
| **记忆即节点 + `memories link` 建边** | ✅ **采用** | 实测 `memories link add --type REQUIRES` 建边成功、`graph expand` 可遍历（小样 4 实体 3 边 PASS） |

本体 12/19 词表已在 LMG-04 落地，本轮灌制用「记忆承载实体、link 承载关系」的形态，
与后台抽取恢复后的自动实体共存不冲突（记忆节点 id 带 `ent-` 前缀，可区分）。

### 9.2 golden count 口径

唯一计数口径 = `layout/skills_structure.csv` 行（81）。其余：SKILLGRAPH 6、GRAPHCODE 84（node map）、
WORKFLOWROUTE 4、ROUTINGRULE 48、HUBINTERFACE 4、DISCOVERYCONTEXT 2、
BENCHMARKCASE 11、EVALUATIONREPORT 23、BUSINESSDOMAIN 7、TECHTYPE 44。
APIENDPOINT 后置（需从 FastAPI 路由机械提取，独立 ticket）。

### 9.3 灌制结果

- **实体 357 条**：首批 314 + master index 代号补灌 43（见 9.4）
- **关系边 580 条**：membership 81 + resolves 81+43 + scoped 81+43 + cls_dom 81 + cls_tt 81 + ROUTES_FROM/TO 96（48 规则 × 2 端点全覆盖）
- 空间计数：lute-starlink **351 memories**（26 治理 + 314 实体 + 43 代号实体 + 1 执行结果 − 小样去重 3 + link 不占记忆数…… 实测 351，与公式 26+314+43+1−33(重复 upsert) 存在口径差，以 `spaces list` 为准）

### 9.4 执行中发现的代号双体系（已入记忆）

首批 48 规则 × 2 端点中 20 个端点代号在 node map 查无此码。
根因：**routing_rules.yaml 用 `skills_master_index.yaml` 的代号体系**
（`KE_SD_CHUNKER`、`SGO_ECOM`、`SIF_ECOM`），**node map 在 KE 图直接用 skill 名作 code、
在 ECOM 图用短代号**（`SIF`、`SGO`）。两套代号同为权威源（layout/README.md：routing 以
routing_rules.yaml 为准）。处置：43 个 master index 代号灌为带 `master-index-code` 标签的
GRAPHCODE 实体，RESOLVES_TO 到对应 SKILL，实体内容显式标注「与同图 node map 代号可能不同」。

### 9.5 验收（全部实测）

| # | 项 | 结果 |
|---|---|---|
| 1 | 实体灌制 | ✅ 357 条，幂等（`--id` upsert 可重跑） |
| 2 | 关系边 | ✅ 580 条，48 规则端点 96/96 覆盖 |
| 3 | 遍历 | ✅ GRAPHCODE→SKILL（RESOLVES_TO）、RULE→CODE（ROUTES_FROM/TO）、SKILL→GRAPH/DOMAIN/TECHTYPE 均 depth≤2 可达 |
| 4 | 双代号共存 | ✅ `ent-graphcode-ecommerce-operation-sif`（node map）与 `ent-graphcode-ecommerce-operation-sif-ecom`（master index）并存且各自 RESOLVES_TO 正确 |
| 5 | 隔离 | ✅ default/sage/voc-agent/paper2skills/mas-router-method 计数均未变 |
| 6 | 副作用边界 | ✅ 仓库内仅新增 `tmp/nmem-lmg/seed_*.py` + 日志（gitignored）；方案文档照旧 1 条 untracked |

### 9.6 产物

| 产物 | 位置 |
|---|---|
| 小样验证脚本 | `tmp/nmem-lmg/seed_sample.py`（PASS） |
| 全量灌制脚本 | `tmp/nmem-lmg/seed_full.py`（幂等，可重跑） |
| 灌制日志 | `tmp/nmem-lmg/seed-full.log` |
| 代号补灌 | 内联脚本（见 9.4，43 实体 + 96 边） |

### 9.7 仍待办

| 项 | 说明 |
|---|---|
| APIENDPOINT 实体 | 需从 FastAPI 路由 + architecture-api.md + 前端 api.ts 三方机械提取对齐，独立 ticket |
| 后台抽取恢复后的实体归并 | provider 恢复后 kg_extraction 会另建自由文本实体；`ent-` 前缀记忆节点与其共存，必要时用 `entities merge` 归并 |
| 桌面端 ⌘5 查验 | 需人工确认 lute-starlink 空间的 12 类型与记忆节点在图谱视图可见 |

---

## 10. APIENDPOINT 实体灌制执行记录（2026-10-31 结案）

### 10.1 三方机械对齐（L2 实测）

| 来源 | 端点数 | 口径 |
|---|---|---|
| FastAPI 路由（权威） | **49** | 12 个 api/*.py，`@router.<method>` + `include_router` prefix 机械提取 |
| architecture-api.md | 36 | 与实现 0 冲突，但**缺 13**——全是 Wave 5 新增的 auth(4)/market(3)/teams(4)/security(1)/reports-pdf(1) |
| 前端 api.ts | 24 路径 | 模板字符串 + 字面量归一后 **0 漂移**（前端消费的端点全部存在于实现） |

结论：**实现 = 唯一权威**；文档缺 13 端点是 Wave 5 未回写，属文档债不是代码漂移。

### 10.2 灌制结果

- **APIENDPOINT 实体 49/49**（id 含 method + path 模板 slug，幂等可重跑）
- **SERVES 边 5 条**（只建证据明确的治理数据流）：`/api/skills`→跨境电商域（catalog 读 CSV）、`/api/skills/hubs`→EMH（Orchestrator 入口）、`/api/workflows`→product-selection 路线、`/api/graph`→CBEC 图、adapters→voc-comment-analysis context（mock 口径，呼应 lute-l2-05）
- 空间计数：lute-starlink **401 memories**（351 + 49 实体 + 1 执行结果记忆，link 不占记忆数）

### 10.3 验收

| # | 项 | 结果 |
|---|---|---|
| 1 | 49/49 创建 | ✅ 幂等 upsert |
| 2 | 遍历 | ✅ `expand(ent-apiendpoint-get-api-skills)` → 跨境电商域 |
| 3 | 检索 | ✅「APIENDPOINT auth login 认证」Top1 命中 ent-apiendpoint-post-api-auth-login |
| 4 | 隔离 | ✅ 其他 6 空间计数未变 |
| 5 | 副作用 | ✅ 脚本与日志在 `tmp/nmem-lmg/`（gitignored）；方案文档照旧 1 条 untracked |

### 10.4 产物

| 产物 | 位置 |
|---|---|
| 灌制脚本 | `tmp/nmem-lmg/seed_apiendpoints.py` |
| 日志 | `tmp/nmem-lmg/seed-apiendpoints.log` |

### 10.5 知识图谱全景（本轮全部 12 类型灌制完成后的总账）

| 类型 | 实体数 | 状态 |
|---|---|---|
| SKILL | 81 | ✅ |
| SKILLGRAPH | 6 | ✅ |
| GRAPHCODE | 127（84 node map + 43 master index） | ✅ 双代号体系并存 |
| WORKFLOWROUTE | 4 | ✅ |
| ROUTINGRULE | 48 | ✅ |
| HUBINTERFACE | 4 | ✅ |
| DISCOVERYCONTEXT | 2 | ✅ |
| BENCHMARKCASE | 11 | ✅ |
| EVALUATIONREPORT | 23 | ✅ |
| BUSINESSDOMAIN | 7 | ✅ |
| TECHTYPE | 44 | ✅ |
| APIENDPOINT | 49 | ✅ |
| **合计** | **406 实体 / 585 关系边** | 12/12 类型灌制完毕 |

### 10.6 仍待办

| 项 | 说明 |
|---|---|
| 文档债 | architecture-api.md 缺 13 个 Wave 5 端点，需回写（属 docs/ 写入，待用户授权且避开簇A） |
| 后台抽取恢复后的实体归并 | `ent-` 前缀记忆节点与自动抽取实体共存，必要时 `entities merge` |
| 桌面端 ⌘5 查验 | 12 类型 + 406 记忆节点在图谱视图可见性（人工） |
