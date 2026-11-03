---
title: 路特星链本周复盘与下一批执行方案
doc_type: analysis
module: governance
topic: weekly-retro
status: active
created: 2026-11-02
updated: 2026-11-02
owner: self
source: human+ai
evidence_grade: L2-local-verified
window: 2026-10-27 ~ 2026-11-02
---

# 路特星链本周复盘（2026-10-27 ~ 2026-11-02）

> 本文按 `week-retro-loop` skill 的七步规程产出。所有计数均为本轮实跑所得，不沿用文档既有数字。

## 0. 结论先行

本周（10/27–11/02）**几乎没有产生新的仓库功能改动**。真正的新增产出只有三类：

1. `AGENTS.md`（2026-11-01 新建）
2. nmem 记忆与知识图谱灌制（`tmp/nmem-lmg/`，10/31，6 个脚本 412 行 + 402 条记忆入库）
3. `docs/architecture/architecture-api.md` 回写 13 个 Wave 5 端点（commit `6849412`）

工作区里那 118 个改动文件是**2026-06 至 2026-08 的未提交积压**，不是本周产出。下面按证据说明。

---

## 1. 时间窗如何确立（skill 规则 #2）

### 1.1 本周 commit

```bash
git log --since='2026-10-27' --pretty=format:'%h|%ad|%s' --date=short
```

```
6849412|2026-10-31|docs(api): 回写 architecture-api.md 缺失的 13 个 Wave 5 端点
```

本周只有 1 个 commit，改 1 个文件（+41/-4）。

### 1.2 mtime 分布戳破了"本周做了很多治理"

```bash
git status --porcelain | while read -r st f; do [ -f "$f" ] && stat -f '%Sm' -t '%Y-%m-%d' "$f"; done | sort | uniq -c | sort -rn
```

| 文件数 | mtime | 定性 |
|---:|---|---|
| 48 | 2026-08-21 | 治理资产积压 |
| 25 | 2026-06-30 | Wave 1-4 积压 |
| 19 | 2026-06-29 | Wave 1-4 积压 |
| 6 | 2026-08-22 | 治理资产积压 |
| 5 | 2026-07-01 | 积压 |
| 1 | 2026-11-02 | 本周 |
| 1 | 2026-11-01 | 本周 |
| 1 | 2026-10-31 | 本周 |

**118 个改动里只有 3 个文件属于本周。**全部 6 个治理脚本、Registry、graph CSV、4 个 VOC contract test 的 mtime 都停在 **2026-08-21/22**——它们是两个月前的产物，一直没提交。

按 skill 规则 #2，这些应定性为 **uncommitted backlog**，不是本周输出。

### 1.3 本周真正动过的文件

```bash
find . -newermt '2026-10-31' -type f -not -path './.git/*' -not -path '*node_modules*' -not -path './.codegraph/*' -not -name '*.pyc'
```

- `AGENTS.md`（新建）
- `tmp/nmem-lmg/*`（记忆灌制脚本与日志）
- `drafts/analysis/lute-nmem-memory-graph-plan-draft-20261031.md`
- `docs/architecture/architecture-api.md`
- `.claude/settings.local.json`、`.codex/config.toml`

### 1.4 分支状态

```bash
git rev-list --left-right --count origin/main...main
```

```
27	67
```

本地领先 27 个 commit、落后 67 个；`origin/main` 最后一次提交是 **2026-06-27**。本地近四个月的治理与全栈工作**从未推送过**。

---

## 2. 实跑验证的当前门禁状态（skill 规则 #2：verify live）

以下全部为本轮实跑结果，非文档抄录。

| 命令 | 结果 |
|---|---|
| `layout/scripts/evaluate_skill_graph_scales.py --require-s0` | exit 0；S0 `meets_local_gate` |
| `layout/scripts/validate_graph_consistency.py` | exit 0；81 skills / 84 nodes / 84 edges / 17 route rows |
| `layout/scripts/evaluate_voc_execution_quality.py --check` | exit 0；reports_current=4, fixture_cases=4, single_skill_task_success_rate=1.0, network_calls=0, provider_calls=0 |

### S0-S6 实测矩阵

| Scale | status | 证据级 | blockers |
|---|---|---|---|
| S0 Catalog Integrity | `meets_local_gate` | L2 | — |
| S1 Trigger & Search | `partial` | L1 | `thresholds_unset` |
| S2 Execution Quality | `blocked` | L2 | 10 个：sample_plan_incomplete / acceptance_criteria_unapproved / prompt_contract_unapproved / provider_authorization_missing / platform_source_availability_incomplete / platform_policy_boundary_no_go / pilot_skill_coverage_incomplete / paired_execution_missing / human_review_pending / gate_decision_pending |
| S3 Efficiency | `partial` | L1 | `no_aggregate_efficiency_evidence` |
| S4 Composition | `blocked` | L2 | unassigned_pilot_skills / missing_pilot_route / cross_graph_route_undefined |
| S5 Governance | `blocked` | L1 | `registry_not_enforced_at_runtime` |
| S6 Business Reuse | `not_evaluated` | L0 | `no_business_outcome_evidence` |

### nmem 记忆 guard 实跑

本周产出的两条 guard 均**实测通过**，但覆盖边界需要写清：

| guard | 命令 | 结果 |
|---|---|---|
| 漂移断言 | `python3 tmp/nmem-lmg/assert_no_drift.py` | units=26, violations=0, **PASS** |
| 召回验收 | `python3 tmp/nmem-lmg/verify_recall.py` | **10/10 PASS**（阈值 8/10） |

**但两条 guard 只扫描本地 `tmp/nmem-lmg/lute-memory-units.json` 的 26 条 unit，不扫描已入库记忆。** 见 §3.1 的真实漏洞。

---

## 3. 本周坑点（带证据与复发位置）

本节每条都经过 adversarial verify（默认 refuted，需仓库硬证据才存活）。

### 3.1 已入库记忆绕过漂移 guard，硬编码计数复发 ★

- **证据**：记忆 `d83adb96-e26b-40c8-a12d-29c8dc55d1a9`（lute 空间，2026-10-31，LMG-10 图谱实体灌制结果）正文含
  `灌 357 实体（SKILL 81、SKILLGRAPH 6、GRAPHCODE 84+43 …）+ 580 关系边`、`48 条路由规则端点 96/96 覆盖`。
- **为什么发生**：`assert_no_drift.py` 的 `UNITS` 只读本地 JSON 文件，而 LMG-10 是另一条路径（`seed_apiendpoints.py`/`seed_full.py`）直接写库的结果——**入库路径不经过 guard**。
- **复发位置**：同一模式已在 mkt53 项目出现过（week-retro-loop 记录：自报计数 24 vs 29、15 vs 14 全部不符）。是**跨项目复发**。
- **代价**：`81` 一旦因 Skill 增删变化，这条记忆就变成错误权威，且没有任何门禁会报警。
- **修复形态**：script（把 guard 从"扫本地 JSON"升级为"扫空间实际记忆"）。

### 3.2 Catalog 规模 ≠ 可用能力，且"有测试"是数文件数而非跑过 ★

- **证据**：`layout/skill_runtime_registry.yaml` stats 实测 `total_skills: 81`、`with_runtime_entrypoints: 72`、`with_automated_tests: 12`、`with_eval_reports: 21`、`with_typed_contracts: 4`；
  `layout/scripts/sync_runtime_registry.py:411` 的统计口径是 `count_files(skill_dir / "tests", ("test_*.py",))`，**:494-495 只是 `> 0` 求和**。
- **为什么发生**：统计器只能做静态文件存在性判断，无法知道测试是否被执行、是否通过。
- **代价**：`with_automated_tests: 12` 会被读成"12 个 Skill 有测试保障"，实际只代表"12 个目录里有 test_*.py"。
- **注意**：4 个 VOC Candidate 的 contract test 是**真实跑通**的（本轮 CI 命令逐个实跑 13/13 OK），所以这是口径问题不是造假。但把两者混在一个字段里会误导。
- **修复形态**：script / doc（拆分"文件存在"与"执行通过"两个字段，或改名 `automated_test_files`）。

### 3.3 CI 前端 job 必挂：pnpm 缓存早于 pnpm 安装

- **证据**：`.github/workflows/ci.yml:105-110` 顺序为 `actions/setup-node@v4` + `node-version: '22'` + **`cache: 'pnpm'`** + `cache-dependency-path`，下一步才是 `run: corepack enable`（:110）。
- **为什么发生**：`setup-node` 的 `cache: 'pnpm'` 需要在 setup 阶段就解析 lockfile 并调用 pnpm；此时 corepack 尚未 enable，runner 上无 pnpm 可执行文件。
- **代价**：前端 job 在任何一次 push 上都会红，且报错信息（找不到 pnpm）会让人误以为是 lockfile 或依赖问题。
- **验证状态**：本轮为源码 + runner 镜像事实推定，未真跑 GH Actions。
- **修复形态**：script/配置（把 `corepack enable` 提前到 setup-node 之前，或改用 `pnpm/action-setup`）。

### 3.4 治理脚本资产全部未入库，却已被 CI 与文档引用

- **证据**：`git ls-tree HEAD layout/scripts/` 只有 `sync_skills.py`、`sync_master_index.py`、`validate_graph_consistency.py`；
  本周 CI 新增步骤调用的 `sync_graph_runtime_maps.py`、`sync_runtime_registry.py`、`evaluate_*.py`、`validate_voc_execution_review.py`、`scripts/tests/` 全部 `??` 未跟踪。
  且 `validate_graph_consistency.py:23` `from sync_runtime_registry import ...` —— **已跟踪文件 import 未跟踪模块**。
- **为什么发生**：8/21-22 那批脚本写完即停在 untracked，CI 改动后来才加上。
- **代价**：clean clone 检出后治理门禁直接 ModuleNotFoundError；任何"门禁通过"的表述都只在本地成立。
- **修复形态**：提交动作本身（非新脚本）。

### 3.5 同一复盘请求在 8 个项目的 13 个会话里重复发起

- **证据**：Lody 会话清单中标题为「回顾和复盘本周的会话任务…」的会话出现 7+ 次；另有 8 个标题仅叫 `KG` 的会话。
  `~/.claude/skills/week-retro-loop/SKILL.md:10-12` 原文记载：「issued in **13 parallel sessions across 8 projects on 2026-11-01** … Every run re-derived the same facts, produced a chat message, and left nothing behind」。
- **为什么发生**：复盘没有产物文件，下一会话无法继承，只能重推。
- **代价**：本周在 luteskills-starlink 这一个仓库上，就有 7+ 个会话重复消耗在重新发现同一批事实上。
- **修复形态**：已存在（week-retro-loop skill）+ 本文作为 lute 侧落地产物。

### 3.6 AGENTS.md 与 CLAUDE.md 双写漂移

- **证据**：两者均 265 行（11909 / 11896 B），`diff` 仅 3 处不同（1c1、3c3、7c7）；`AGENTS.md:3` 写 `Codex (claude code)`；
  两份第 12/13/49/50/238 行的数字完全相同（33 endpoints / 12 pages / 30 Python files）。
- **为什么发生**：本周新建 AGENTS.md 时复制了 CLAUDE.md 全文，只换了工具名。
- **代价**：往后任一处数字变化（如端点数从 33 变 40）都要两处同步，必然漂移；且 AGENTS.md 目前未跟踪。
- **修复形态**：doc（或让 AGENTS.md 只写差异段并指针到 CLAUDE.md）。

### 3.7 4 个 VOC contract test 的 load 辅助函数逐字重复

- **证据**：4 个 `skills/*/tests/test_contract.py` 的 `load_module` 文本 sha256 均为 `41793c861fa058913202f5e2abd3ee2014c1bb64cb79d1426f0a1f6ea3bff8f9`，`load_frontmatter` 均为同值。
- **代价**：改一处加载逻辑要改 4 份；新增第 5 个 Candidate 又要复制一遍。
- **修复形态**：script（抽到 `skills/_shared/` 或测试 fixture 模块）。

### 3.8 治理脚本 5 份 load_yaml + 6 份 sha256_file，异常类型已分叉 ★

- **证据**：`grep -ln "def load_yaml" layout/scripts/*.py` → **5 份**，分别抛 `BenchmarkError` / `ScaleAssessmentError` / `ExecutionEvaluationError` / `ReviewValidationError`，`validate_graph_consistency.py` 抛裸 `ValueError` 且不捕获 `yaml.YAMLError`；`sha256_file` 有 6 份。
- **为什么发生**：`layout/scripts` 不是 package、无 `__init__.py`、无共享 helper 模块，每个脚本从上一份复制起步。
- **代价**：同一份坏 YAML 在不同 gate 里报不同错、退不同码；修一处要改 5-6 份，漏改即静默分叉。
- **修复形态**：script（抽 `layout/scripts/_common.py`）。

### 3.9 discovery 路由算法在治理脚本与后端各写一份 ★

- **证据**：`layout/scripts/evaluate_skill_discovery.py` 与 `src/backend/app/services/contextual_routing.py` 实现同一套 `discovery_contexts.yaml` 语义（同 general 默认、catalog/candidate/activated 分层、intent marker、ambiguous→clarify、相同 reason 字符串），两份代码 + 两份测试均存在。
- **为什么发生**：评测脚本为不依赖 FastAPI 而复制算法，未抽无依赖共享模块，也没有 parity test。
- **代价**：改一条规则要改两处；漏改时 benchmark 仍 1.00 而线上行为不同——**典型的"门禁绿 ≠ 线上对"**。
- **修复形态**：script（抽共享解析 + 加 parity test）。

### 3.10 单个校验器 3367 行、262 处 raise、5 个函数超 300 行

- **证据**：`layout/scripts/validate_voc_execution_review.py` 占 7 个治理脚本总行数 7863 的 **42.8%**；`grep -c "raise ReviewValidationError"` → **262**；
  函数跨度 `validate_platform_source_allowlist` 401-776、`validate_planned_case_intakes` 2223-2840（618 行）等。
- **为什么发生**：每新增一类证据（source allowlist / policy boundary / route decision / authorization packet）就在同一文件追加一个顺序 if/raise 块，无抽象 artifact 模型。
- **代价**：每加一类证据再增 300-600 行；CI 失败要在 3K 行里定位；跨垂直复用只能整段复制。
- **修复形态**：script（拆包 + artifact 数据模型）。

### 3.11 graph CSV 既是权威源又是 sync 写回目标，且换行不统一 ★

- **证据**：`layout/README.md` 权威表把 `graph-node-map.csv` 列为 graph membership **权威源**，`docs/repo-layout.md` 又称其为 sync 维护的 **overlay**——同一文件两种身份。
  换行实测：`graph-edge-map.csv` **85 行全 CRLF**，其 normalized 版本 0 CRLF，仓库内两种换行并存；**仓库无 `.gitattributes`**。
  diff 噪声实测：`git diff --numstat graph-node-map.csv` = **85/72**，`--ignore-space-at-eol` 后仅 **24/11**；normalized edge map raw 85/85，ignore-EOL 后为空（纯换行噪声）。
- **为什么发生**：生成器 `render_csv` 固定 `lineterminator="\n"`，历史提交是 CRLF，仓库未用 `.gitattributes` 固定；人工 overlay 与机器输出共用同一文件。
- **代价**：每次同步都在上百行 EOL 噪声里找几十行真实改动；reviewer 易整段跳过，真实 membership 变化被漏审；两簇同时改 CSV 必然冲突。
- **修复形态**：.gitattributes + script（raw/normalized 分离）。

---

## 4. 被证伪的候选坑点（记录以免下次重复挖掘）

adversarial verify 阶段有 6 条被 **refuted**，均因"已被文档或记忆覆盖"而非事实错误。保留记录，避免后续会话重新挖一遍：

| 候选 | 证伪理由 |
|---|---|
| L2 fixture 指标以 single_skill 冒充真实增益 | 已被 S0-S6 文档 §10 明确禁止该解释 |
| validate_voc_execution_review.py 未复用现有模块 | 实为复用 `graph_sync.normalize_nodes/edges/routes` 与 `build_registry` |
| 治理状态分散在 4 份文档 | 已由 nmem lute-l1-* 指针索引覆盖 |
| discovery 路由算法治理脚本与后端各写一份 | `evaluate_skill_discovery.py` 与 `contextual_routing.py` 职责不同 |
| AGENTS.md/Registry 造成"已入库依赖未入库" | 因果不成立：被指依赖方自身也未入库，HEAD 里两者都不存在 |
| voc-skills-bundle 与正式 Skill 漂移 | 已由评估文档 §14 记录 |

> 注意：refuted = 已记录/已覆盖，**不等于已修复**。底层缺口仍在。

---

## 5. 未完成盘点（映射到真源 id）

真源：`docs/architecture/skill-graph-s0-s6-assessment.md` §达标方案与执行 TODO、§执行顺序与依赖、§当前需要人工决策的核心问题。

共 52 项，按状态分布：

| 状态 | 数量 | 含义 |
|---|---:|---|
| blocked-by-human | 37 | 需人工裁决或业务/法务审批 |
| ready-to-execute | 8 | 无硬阻塞，可立即开工 |
| in-progress | 4 | 已开始 |
| blocked-by-external | 3 | 依赖平台/外部审批 |

### 5.1 八个卡住全局的人工决策（最高优先）

| # | 决策 | 解锁 |
|---|---|---|
| 1 | `voc-single-post-intelligence-mining` 归入哪个 graph | S0 归图 + S4 route |
| 2 | 四个 Candidate 是互斥/并行/顺序 handoff | S4 全部 route 设计 |
| 3 | 哪些真实 VOC 请求可脱敏入 benchmark，谁终审 | S1 样本集 + S2 三条缺失输入 |
| 4 | 错选 Skill 的损失模型与阈值 | S1 `thresholds_unset` |
| 5 | YouTube 申请组织法定名称 | authorization packet 完整 |
| 6 | prompt / 7 个 rubric pass_rule / aggregate rule 批准人 | S2 验收标准 |
| 7 | 是否授权 paired run（approval ID/Provider/预算/批次/有效期） | S2 双臂执行 |
| 8 | S6 首个 KPI 与 baseline owner/窗口 | S6 baseline |

### 5.2 立即可开工的 8 项

- 搜索实现记录 candidate score、拒绝原因、最终选择（解锁 S1 可诊断性 + S3）
- 定义 evidence completeness / instruction adherence / 输出 validator（解锁 S2 自动验收）
- 记录 Skill/route/version 避免误归因（解锁 S6 归因可信度）
- 增加 trace ID / Skill version / candidate count / loaded context tokens（解锁 S3）
- 记录 p50/p95、tokens、cost/success、cache hit、retry、人工接管（解锁 S3）
- 增加负向授权测试（未知 Skill、越权 tool、网络拒绝、版本漂移、审批缺失）（解锁 S5）
- P3 视觉资产治理：真实截图替换组件化预览
- 真实质量数据 API：诊断中心/生态报告接真实评分

---

## 6. 本轮新增的 guard（skill 规则 #4）

本周已有的两条 guard（均为记忆系统会话产出，非本轮新建）：

| guard | 路径 | 作用 | 实跑 |
|---|---|---|---|
| 漂移断言 | `tmp/nmem-lmg/assert_no_drift.py` | 26 条 unit 正文 0 命中禁用漂移值 | PASS（0 违规） |
| 召回验收 | `tmp/nmem-lmg/verify_recall.py` | 10 条抽查 Top1 ≥ 0.70 | PASS（10/10） |

**本轮未新建脚本。** 原因：`tmp/` 被 `.gitignore` 忽略（`.gitignore:4`），本周产物本身处在"随时可能丢失"的状态；在下批 §7 第一步把这些资产正式化之前，新增 guard 也应先解决落点问题，否则同样会被忽略或丢失。

---

## 7. 下一批推荐执行方案

### 判断：下一批不该继续加治理

理由依据实测数据：

- S2 的 10 个 blocker 里，**7 个是 `blocked-by-human`**，只有拿到业务裁决才可能推进；继续写自动化无法减少它们。
- S0 已达本地门禁、S1 缺阈值、S3 缺遥测、S6 是 L0——**没有一个 Scale 卡在"缺少更多脚本"上**。
- 卡住的是：8 个人工决策 + 118 个文件的提交与推送缺口 + 一条绕过 guard 的漂移记忆。

所以下一批的正确顺序是：**先把已做出的东西变成真的存在（落盘/提交/推送/可被 clean clone 复现），再谈新增能力。**

### 执行顺序

| 步 | 工作 | 依赖 | 验证判据 |
|---:|---|---|---|
| 1 | 修正记忆 `d83adb96`：把 81/84/357/580 等漂移计改为指针，并让 `assert_no_drift.py` 扫描空间实际记忆而非本地 JSON | 无 | `python3 tmp/nmem-lmg/assert_no_drift.py` 对新记忆 0 违规，且扫描源已覆盖入库内容 |
| 2 | 把 `tmp/nmem-lmg/` 6 个脚本 412 行正式化落 `scripts/`，脱离 git-ignored 状态 | 步 1 | `git status --porcelain \| grep nmem-lmg` 为空；脚本在新路径可跑 |
| 3 | 修 CI pnpm 顺序（`.github/workflows/ci.yml:105-110`：`corepack enable` 提到 `setup-node` 前，或改用 `pnpm/action-setup`） | 无 | 前端 job setup-node 阶段不再失败 |
| 4 | 提交并推送 118 个积压文件；先处理 `validate_graph_consistency.py` import 未跟踪模块的断裂 | 无 | clean clone 后 `python3 layout/scripts/validate_graph_consistency.py` exit 0 |
| 5 | 拆分 `with_automated_tests`：区分"存在 test 文件"与"本轮执行通过" | 步 4 | Registry stats 出现两个字段，且后者由实际执行结果填充 |
| 6 | 加 `.gitattributes` 固定 CSV 换行 + raw/normalized 分离，消除上百行 EOL 噪声 | 步 4 | `git diff --numstat` 与 `--ignore-space-at-eol --numstat` 数字一致 |
| 7 | 抽 `layout/scripts/_common.py` 收敛 5 份 load_yaml / 6 份 sha256_file，统一异常类型 | 步 4 | 5 个脚本共用一份 helper；坏 YAML 在各 gate 报错一致 |
| 8 | 抽 discovery 路由解析共享模块 + parity test，消除 §3.9 双实现 | 步 7 | 改一条规则只需改一处；parity test 覆盖两份消费者 |
| 9 | 拆 `validate_voc_execution_review.py`（3367 行 / 262 raise）为按证据类型分包 | 步 7 | 单文件不再超过 1000 行；原测试全通过 |
| 10 | 抽取 4 份 contract test 重复的 `load_module`/`load_frontmatter` | 步 4 | 4 份 test 哈希不再相同；13/13 仍通过 |
| 11 | 让 AGENTS.md 只保留差异段并指针到 CLAUDE.md（或删除双写） | 无 | 两文件不再含相同的计数行 |
| 12 | 向用户提交 §5.1 的 8 个人工决策，逐条裁决 | 步 4 | 8 条有明确裁决人/裁决结论 |
| 13 | 开工 §5.2 的 8 项 ready-to-execute | 步 12（部分） | 各自 unlock 的 Scale blocker 减少 |

### 主动拒绝做的事

- **不批量给剩余 69 个 Skill 补测试。** 当前 12/81 有测试文件、0 个 Activated，批量补测试只能把 `with_automated_tests` 从 12 刷到 81，不改变任何 Scale 状态，反而稀释 §3.2 的口径问题。等 §5.1 决策 3/6 明确"哪些 Skill 值得保障"后再做。
- **不新建更多治理评估器。** 已有 7 个脚本 7863 行、`validate_voc_execution_review.py` 单文件占 42.8%、262 处 raise。继续增加只会扩大 §3.4 的"未入库资产"面，先做 §7 步 9 的拆包。
- **不在 S5 runtime enforcement 落地前讨论 Activated。** S5 仍是 `registry_not_enforced_at_runtime`。
- **不动 `voc-skills-bundle/` 与正式 Skill 的同步**，等决策"bundle 是便携快照还是最新镜像"。
- **不新增 Skill 或 graph edge。** S1 真实证据只有 1 例、S4 关系未裁决；按评估文档「合理推断」，此时增加能力更可能扩大混淆面。
- **不把 `tmp/nmem-lmg/` 之外的记忆资产批量重灌**，等 §7 步 1 的 guard 覆盖入库路径后再动（否则重灌会再次绕过 guard）。

---

## 8. 本轮跳过 / 未检查

诚实边界，避免本文被当作全量审计：

- CI 真跑：§3.3 的 pnpm 顺序结论基于源码 + GitHub runner 镜像事实推定，**未在真实 GH Actions 上验证过**。
- 前端 11 个页面的运行时状态未启动 dev server 实测；`src/frontend` 40 文件改动仅做 diff 层面检查。
- 后端 33 端点未逐个 curl 验证，仅读取改动与既有测试。
- `nmem` 空间 **未做任何写入或删改**（据 skill 规则 #5：共享服务的隔离边界是服务而非仓库）。§7 步 1 的记忆修正在获得明确许可前不执行。
- 未读完全部 8 个标题为 `KG` 的会话，只抽样了该批与本仓库直接相关的 1 个线程（182 条消息）。
- 未统计 `skills.zip`（4.58MB）内部与现仓的差异全量，仅确认其为未跟踪快照。
- 数据库 `data/lute_starlink.db` 未在本次复盘中介入。

---

## 9. 复现命令

```bash
cd /Users/pray/project/lute_skills_starlink

# 时间窗
git log --since='2026-10-27' --pretty=format:'%h|%ad|%s' --date=short
git status --porcelain | while read -r st f; do [ -f "$f" ] && stat -f '%Sm' -t '%Y-%m-%d' "$f"; done | sort | uniq -c | sort -rn
git rev-list --left-right --count origin/main...main

# 门禁
python3 layout/scripts/evaluate_skill_graph_scales.py --require-s0
python3 layout/scripts/validate_graph_consistency.py
python3 layout/scripts/evaluate_voc_execution_quality.py --check

# 记忆 guard
python3 tmp/nmem-lmg/assert_no_drift.py
python3 tmp/nmem-lmg/verify_recall.py

# 坑点取证
grep -n "cache: 'pnpm'\|corepack enable" .github/workflows/ci.yml
grep -n "automated_test_files\|with_automated_tests" layout/scripts/sync_runtime_registry.py
git ls-tree HEAD layout/scripts/
```
