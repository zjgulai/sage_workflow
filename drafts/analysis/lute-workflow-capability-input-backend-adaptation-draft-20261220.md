---
title: Sage 标准工作流能力输入后台适配方案
doc_type: analysis
module: workflow
topic: capability-input-backend-adaptation
status: draft
created: 2026-12-20
updated: 2026-12-20
owner: self
source: human+ai
---

# Sage 标准工作流能力输入后台适配方案（草案）

> 路径约定：`WF/` = `/Users/pray/project/Sage_hub/sage_workflow`（本仓），`SOUL/` = `/Users/pray/project/Sage_hub/Sage-Native-soul`（灵魂仓）。
> 标记约定：`[事实]` = 已实测或已被双视角对抗校验确证，附路径；`[推断]` = 由事实直接支撑的判断；`[待裁决]` = 依赖对端或用户拍板。
> 输入：`WF/tmp/deep-analysis-20261220/`（synth-soul / synth-sage / gap-matrix / 三方案 / salvage 残稿）、双视角校验结果、`SOUL/drafts/analysis/analysis-capability-ingestion-batch-plan-draft-20261220.md`。

## 0. 执行摘要与定位结论

### 0.1 一句话定位

本仓 = **Sage 标准工作流的能力供给后台**（生产、自检、映射、留痕、候选投递），**不是**工作流运行引擎、不是 Store、不是宿主；灵魂仓 `SOUL/docs/contracts/` 是契约与语义的唯一权威，本仓只产「投影 + pinned mirror + 映射规范件」三类件，**所有动作只发生在本仓工作树内**，不反向写入 soul、不自宣绑定、不自宣上架。

### 0.2 定位结论的四条实测支撑

1. `[事实]` **作为工作流供给方当前判定为不可供给**：`WF/presets/workflows.json` 8 条 `wf-a-market..wf-h-enable` 的 `steps` 键 8/8 不存在（仅有 persona + member_skills 平铺 + `pending_supply_count` 合计 224），soul 标准明文「steps 全为 0，一条都不合格、不得进 AccessPlan」；且 `WF/docs/adr/ADR-0026` 已明文否决「把 graph routes 直接导出为工作流」、选择降维成说明书。所以适配主轴不是修工作流字段。
2. `[事实]` **本仓真正被 soul 承认的能力面是「治理与编译 machinery」而非 259 技能本体**：soul 正式层 `SOUL/docs/integration/sage-repo-contribution-pointer-stable.md` §`sage_workflow` 复核后 11 条能力边 = supporting 3（`D08-10` market_compiler/compile_sanbao_market 编译器与 `--check` 门禁、`D10-07` gate.py fail-closed step runner、`D08-03` skill_runner/skill_sandbox Policy Gate）+ context 1（`D10-04`）+ none 7，**candidate 归零**。这三条恰好就是「能力输入后台」的骨架件 —— 定位与本仓既有强项吻合，但边界比本仓自我叙事窄得多。
3. `[事实]` **能力供给后台的原料骨架已具备**：`WF/layout/skill_runtime_registry.yaml` 实测 259 total / 74 typed contracts / 72 canonical entrypoints，72 个入口 100% 同时满足 typed + `network_access ∈ {denied, restricted}` + `risk ∈ {low, medium}`（denied 41 / restricted 31），这正是 soul M1/M2 最稀缺的两件（强契约 + 权限可判定）。
4. `[事实]` **但门禁结论目前不可归因**：`WF/scripts/gate.py:166-198` 有按 `is_file` 条件插入的步骤（脚本改名即静默跳过）、`.github/workflows/ci.yml` 引用 `gate.py` 计数为 0、磁盘 72 份 `skills/*/tests/test_s5_contract.py` 在 gate 与 CI 挂载计数均为 0、`WF/data/lute_starlink.db` 15 表中 14 表 0 行（仅 `skill_market_telemetry`=7）。按 soul 口径「空表即该能力链无吞吐证据，仅通过单测不计为已运行」。

### 0.3 因此适配 = 三件事，不是再加门禁

```
建唯一映射台账（capability_supply_map）  +  装上门禁牙齿（fail-closed + 落库留痕）  +  走候选通道（supporting，上限 M2）
```

### 0.4 授权边界（写死在方案前言，任何对外声明须逐条复读）

- `[事实]` 短期证据上限 **M2**（合成夹具离线盲测过 `store-official` 五道硬门）；Wave 1 实际只到 M1。M3/M4 属企业职责胜任域三实体、物理分域，**严禁由供给侧自宣**，本方案不自达、不承诺。
- `[事实]` 首批供给的 `store_registry_state` 一律 `not_registered`，对外措辞一律「候选供给层 · 自测级」，禁止「已通过 Sage 接入验收」「已获企业生产验证」「生产可用」「closed-loop」。
- `[事实]` 外部供给方正式接入通道（DEV-10 P-06）排第三波且 E27 门槛另行裁定 ⇒ 首批只能官方自建路径。
- `[事实]` 灵魂仓文档与契约目录**不授予**本仓修改下游源码、发布或真实经营动作的权限。
- `[事实]` `WF/docs/reviews/capability-map-and-backlog-20261214.md` §0.1（提交 `7ca9a4ee`）已实测：`/Users/pray/project/QoderWork/sage_workflow` 全盘不存在、git 历史从未含 ADR-0006..0025，**该回收项作废**，本方案不再列为待办（三份原方案与 gap-matrix 冲突 11 沿用了旧说法，此处按校验结论覆盖）。

### 0.5 与灵魂仓既有裁定的关系（冲突以灵魂仓为准）

soul 现行口径把本仓定为「外源候选池 T1 成员、非产品仓、非契约对象、`not_in_selected_matrix`、本轮未提出晋升」（`SOUL/docs/integration/sage-repo-contribution-pointer-stable.md` §source-pool-tier 与 §`sage_workflow`）。`[推断]` 这意味着本方案的全部 Wave-0/1 动作在身份裁定前属**本仓自治投资**，可改善本仓质量且构成晋升证据，但**不可兑换为任何上架、绑定或对外结论**。故第 5 节把「身份晋升提案」列为 WP-01 前置，第 9 节决策点 1 请求拍板。

## 1. 双方现状

### 1.1 本仓现状：四层工作流表示（核心整改对象）

`[事实]` 四套互不校验、互不同源、命名空间互异的工作流表示，实测无任何治理脚本交叉校验（`WF/scripts/` 与 `WF/layout/scripts/` 下仅 `layout/scripts/tests/test_runtime_governance.py` 引用 `routing.py` 的 `WORKFLOWS`）：

| # | 表示 | 位置 | 实测内容 | 断裂点 |
|---|---|---|---|---|
| a | 预设归组 | `WF/presets/workflows.json` | 8 条 `wf-a-market..wf-h-enable`，字段全集 = id/name/description/categories/persona/member_skills/member_experts/pending_supply_count | **`steps` 键不存在**；无 next/condition/enterConditions/handoffConditions/timeoutPolicy/stopCondition |
| b | 生成手册 | `WF/skills/workflow-*/`（8 份，由 `WF/scripts/build_workflow_skills.py` 从 a 渲染） | 磁盘只有 `SKILL.md`，无 `scripts/`、无 `references/` | registry 投影 `contract.status=summary_only`、`executable=false`、`entrypoint=null`、五个 `declaration_sources` 全 `default_fail_closed`；分块按 `n_members//5` 机械切 |
| c | 运行时模板 | `WF/src/backend/app/services/routing.py:11` | 硬编码 4 条，id 命名空间 `product-selection / gtm-launch / operations-optimization / supply-chain` | 与 a、b 完全不同名；无生成关系；无成员技能有效性校验 |
| d | 图路由 | `WF/layout/graph-testing/graph-route-map.csv` | 17 行，且全部隶属 `CBEC_CROSS_BORDER` 一张图 | 语义覆盖 1/6 图；同目录 `graph-node-map.csv` 含 **184 处 `CATALOG_UNASSIGNED`** |

`[事实]` 与灵魂仓可运行工作流 slug 命名空间**零重叠**：`SOUL/docs/contracts/bindings/capability-binding.v1.json` 8 条 entry（workflow 6 + tool_service 2）的 `asset_slug` 为 `voc-opportunity-insight / user-sentiment-analysis / data-collect / voc-nps-estimation / content-review / ad-diagnosis / web-direct-upload-channel / shopify_public_catalog_readonly`，逐 slug 在本仓 `skills/`、`presets/`、registry、catalog 检索全部 0 命中（`data-collect` 仅作为无关词出现在 `WF/skills/da-social-sentiment-tracker/` 正文与 `WF/presets/experts/AGT-044.md`，属词面巧合，不得充当命中）。另有第三命名空间 `VOA/` 的 `paper_to_skills wf-a..wf-y` 与本仓 `wf-a..wf-h` 同前缀异语义。

### 1.2 本仓现状：治理与发布态

| 面 | 实测 | 判读 |
|---|---|---|
| Registry | `WF/layout/skill_runtime_registry.yaml`：total 259 / typed contracts 74 / canonical entrypoints 72 / classified risk 74；8 个 `workflow-*` 全 `summary_only` + `executable=false` | typed 比 executable 多 2（差集 `crisis-statement-approval-checklist`、`opinion-impact-level-checklist`） |
| 权限声明 | `network_access`：denied 43 / restricted 31 / unknown 185；`risk`：low 43 / medium 31 / unclassified 185；`approval_required`：True 70 / False 4 / null 185 | 185 条（71%）无有效声明；无 `permission_ceiling`、无 `required`/`dependency_tier` |
| 运行留痕 | `WF/data/lute_starlink.db` 15 表：14 表 0 行，仅 `skill_market_telemetry`=7；`workflow_runs`/`jobs`/`skill_submissions`/`skill_revisions`/`skill_gate_runs`/`skill_rule_ledgers`/`skill_routing_cases` 全空 | soul 口径直接判「该能力链无吞吐证据」 |
| 门禁 | gate 24 项 + 六道准入（`refinery_service.py:714 get_six_gate_summary`，未全绿 `raise PermissionError`）+ `s5_contract_harness` 强断言 | 门禁是真的，但 fail-open（条件步骤）+ 无 CI 单一入口 + 无落库 |
| Market feed | 本地 `WF/src/backend/app/data/market_catalog.json` 已 259 条含 `kind=workflow`（`catalog_sha256` `ce581174…`）；**生产仍 251 条无 `kind`（`1cdb5884…`）、`workflow-*` 的 SKILL.md 返 404**、`_load_compiled_catalog` 带 `lru_cache(maxsize=1)`（只 rsync 不重启不生效）、`min_sanbao_version=1.0.0` vs 现网客户端 0.2.6 | 发布链路自身有断点；`WF/docs/reviews/sanbao-real-device-delivery-20261214.md`（更新至 12-20）已记录 |
| 触发证据 | `WF/eval/routing-bench.json` 实测 `n_skills=249`、`generated_at 2026-12-07`（落后 catalog 10 条，尽管提交 `b5231b07` 声称已 reanchor）；1313 用例中 8 个 `workflow-*` 作 expected/negative 命中数为 **0**；`hit@1=0.9581` 依赖 `expert_scoped_filter`，`raw_global=0.9033` 已低于 0.94 线 | 以「未进分母」充当通过，正是 soul 判负项 |
| 自证器 | `evaluate_skill_graph_scales.py::assess_s5` 只遍历 4 个 pilot skill（显示 4/4）、`find_registry_execution_enforcers` 只做源码 token grep | 与本仓要满足的证据红线同型缺陷 |
| 权威文档 | `WF/docs/architecture/skill-graph-s0-s6-assessment.md` assessment_date 2026-12-20（S0 meets / S1 partial / S2 blocked×10 / S3 partial / S4 blocked / S5 partial L1 / S6 not_evaluated），但 `architecture-skill-runtime-governance.md` 与本文件正文仍停在 2026-08-22 的 81-skill 口径与 S5=blocked | 两份被 `WF/CLAUDE.md` 列为改动前必读的文档与代码相互矛盾 |

### 1.3 灵魂仓现状（供给侧要对表的六类标准与宪法分母）

- `[事实]` **六类基础资产闭表 + 组合层**：`SOUL/docs/api/sage-standard-six-type-access-and-acceptance-stable.md` §2.1–2.6 = `workflow`(E89) / `workbench`(E90) / `skill`(E91) / `knowledge_base`(E92) / `extension_package`(E93) / `tool_service`(E94)；§2.7 组合层 `expert_template` / `industry_bundle`（D-57/D-85/D-86 #21）。明文「不另增第七类基础资产」「严禁与底层原子资产跨层混算分母（CON-01）」。机器契约侧 `SOUL/docs/contracts/sage-access-plan-v1.schema.json` 的 `AssetKind` 为同集合。
- `[事实]` **宪法分母由门禁强制**（`SOUL/scripts/soul_gate_checks.py::gate_3_constitutional_denominators`）：decisions 86 / glossary 106 / contracts-pin 18 / entities 25 / capabilities 108 / experts 53 / 冷启动席位 required `[5,5,6]` / 优先级 P0 69 · P1 36 · P2 3，并以 `\bD-(\d{2,4})\b` 拦截任何编号 ≥87。`[事实]` 108 = 10 个一级能力域（D01–D10）· 36 个二级 · 108 项三级原子能力；证据态分布 IMPL-GATE 8 / IMPL-PART 27 / SPEC-ONLY 6 / DESIGN 39 / **METHOD 0** / GAP 28。
- `[事实]` **13 条价值流** = 9 BVS + 4 CVS（`SOUL/docs/product/sage-prd-native-operating-system-master-stable.md` L3 层；审计 §CON-01 明确四套口径为分层投影、禁止相加）。陷阱：审计 `D04` 域的原子项数同为 13，两个「13」不同源，任何适配稿不得互换。
- `[事实]` **契约件**：`SOUL/docs/contracts/` 18 份受锁文件 + `contracts-pin.json`（`pin_format=sage-contracts-pin-v1`，generated_at 2026-12-19）；bindings 侧 `capability-binding.v1.json`（11 字段 entry、`seat_id_pattern = ^(MGT-00[1-3]|AGT-0(0[1-9]|[1-4][0-9]|50))$`、五桶 `sanbao_buckets`）与 `seat-bindings.v1.json`；`sage-access-plan-v1.schema.json`（payload 13 必填 / PlanItem 10 必填 / `max_permission_tier` const `read_only` / 禁 `gap-*` 即 422 `EXPLICIT_GAP_NOT_MOUNTABLE`）；`sage-access-receipt-v1.schema.json`；`sage-d04-05-seller-sanitization-v1.json`（18 条 `RULE-*`）；`sage-deterministic-calculators-v1.schema.json`。
- `[事实]` **门禁链条**：D-63 来源三查 → M0→M4 净室晋级 → `GATE-ADM-7D` / `GATE-RUN-7D`（双七维，禁同名混用）→ D-77 四项签认 → `/internal/store-official/` 三权分离五道硬门 → 才生成 AccessPlan；Wave 1（2026-12-18 封版）只允许契约对账与 M0-M1 净室重写、**不得点亮任何供给**。
- `[事实]` **外源接入已由 CIG 承接**：`SOUL/drafts/analysis/analysis-capability-ingestion-batch-plan-draft-20261220.md` 把平台形态定为「能力接入与治理台（Capability Ingestion & Governance）」，六职责含外源仓登记快照、能力化适配、门禁编排、发布与绑定、退出与回收、验效分账，红线为「不建第二套专家目录、第二套事项执行、第二套 Store」。

## 2. 缺口对账表（63 项逐条，不抽样）

来源：`WF/tmp/deep-analysis-20261220/gap-matrix.json`（63 行，逐行提炼，未抽样），按灵魂仓硬性要求 HR-01..56 + 六类检查单 + 量级判定。状态统计：

| 状态 | 计数 | 占比 |
|---|---|---|
| 已满足 | **0** | 0% |
| 部分满足 | 20 | 32% |
| 缺失 | 32 | 51% |
| 冲突 | 11 | 17% |

`[事实]` 无一项目前处于「已满足」，是本表最重要的结论：适配不是补最后几个字段，而是从 0 建对账与归因面。

### 2.1 身份、契约与投影面（HR-01..10）

| 项 | 要求要点 | 状态 | 差距 |
|---|---|---|---|
| HR-01 | slug + 不可变 `pinned_version` + `asset_kind` 六闭表（禁 latest） | 部分满足 | 六闭表只出现 2 类（catalog `kind` = skill 251 / workflow 8）；`WF/src/backend/app/adapters/{amazon,reddit,youtube}.py` 三个事实 tool_service 无身份；version 取自 SKILL.md 而非发布钉版 |
| HR-02 | 进对外目录前须在 `capability-binding.v1.json` 登记 11 字段 entry | 缺失 | 双向皆空：本仓 259 资产 0 条进绑定清单（D-73 ④ ⇒ 全部不得进对外目录）；soul 6 条 runnable slug 本仓不承载；本仓无 binding 镜像件、无 `docs/contracts/` |
| HR-03 | 跨仓引用用不可变 `seat_id`，禁 `specialist-seat-NN` 作主键 | 部分满足 | ID 集与语义已对齐（`WF/presets/experts/` 53 文件名 = AGT-001..050 + MGT-001..003，三席别名逐字一致），缺的是机读化：无 `seat_id` 字段、无 `duty_slot_ids`、无正则校验 ⇒ 最廉价高价值适配点 |
| HR-04 | `engine_interface_version` 匹配 `^[a-z][a-z0-9-]*-v[N]$` 且禁 `gap-*` | 缺失 | 全仓 0 命中；8 条 workflow-* 按现状只能声明 `not_registered`/`planned`，严禁为凑目录伪造标识 |
| HR-05 | 交付物落 5 桶之一；五桶键全存在；自动化桶默认 `enabled:false` | 缺失 | `sanbao_bucket` 0 命中；本仓自有轴是 `business_domain`（跨境电商 242 等）+ `tech_type`，与五桶无语义桥；本仓无 enabled 开关与 partial_blocked 联动概念 |
| HR-06 | 权限硬封顶 `read_only`（PlanItem + Frontmatter `permission_ceiling`） | 缺失 | 259 份 Frontmatter 无一声明；近似物是 registry `network_access`/`risk`/`approval_required`（185 条 null）；`WF/docs/universal-skill-schema.md:323` 的 `allowed` 与上界直接矛盾 |
| HR-07 | 净室三查 D-63/D-78：禁 BOS(SRC-009/015/179) 与 red 仓；交谱系扫描+净室声明+SPDX | 部分满足 | 可复用件在（`security_spector.py` P0 即 reject、`batch_refinery.sanitize_private_context`、`market_compiler.py:132` 5 条宿主禁词），但不含 BOS/red 谱系标识符；无 SPDX 件；扫描无留痕（`skill_gate_runs` 0 行） |
| HR-08 | 形状闭合 `additionalProperties:false` + pin 契约 SHA-256 + 破坏性变更先立 D-NN + 禁第二套注册表 | 部分满足 | 全仓无任何 contracts-pin 文件（find 实测为空）、无 `docs/contracts/`；同构机制在（registry `sources.digests` 5 源 SHA、catalog 三摘要、`check_sanbao_contract_snapshot.py` 的人工裁决重打快照语义） |
| HR-09 | PlanItem 10 必填 + `artifact_delivery` 的 delivery_mode/signature_alg/sha256/subpath | 部分满足 | 可直接映射 3 项（slug、required_connectors、version→pinned_version），缺 7 项；`artifact_delivery` 概念全缺（`compiled_md_sha256`/`bundle_files` 可复用为 artifact_sha256） |
| HR-10 | AccessPlan payload 13 + 信封 6 + verification_hint 3 必填，`payload_sha256` 须等于 canonicalJson 重算 | 缺失 | 由 Store 签发，本仓只需产 PlanItem；但无字节级 canonicalJson 实现 ⇒ consumer 断言②必败；20 模块 90 端点中无计划签发/查询端点 |

### 2.2 状态机、运行真源与工作流包体（HR-11..18）

| 项 | 要求要点 | 状态 | 差距 |
|---|---|---|---|
| HR-11 | ItemState 分项四态 / 整单五态含 partial_blocked / PlanState 六活跃态+expired；ORM choices 与契约 enum 精确相等 | **冲突** | 本仓三套彼此也不自等：`workspaces.py:246 {draft,running,completed,failed}` + Job 默认 pending + gate `pass/warn/fail/running/pending`；无 unknown、无 partial_blocked、无 superseded/expired |
| HR-12 | 必选组件未全绿整单强制 partial_blocked；`retain_safe_components=true` 不得解锁；终态锁定 | 缺失 | `presets/workflows.json` 的 `member_skills` 是无 tier 平铺清单；registry 无 `required`/`dependency_tier`；现门禁是全绿/非全绿二值 |
| HR-13 | 需宿主重启须报 pending + `HOST_RESTART_REQUIRED`；安装/活动版本/启用/当前可用四件事独立记录 | 缺失 | 只有 `POST /install/{id}` 单文件物化；registry 单一 `status: active`（259/259）；ReceiptItem 7 字段 / Receipt 9 字段 / 上报请求 5 必填全缺 |
| HR-14 | 超时/幂等过期不得把 unknown 推成 succeeded/failed；不得换 Idempotency-Key 盲重发；不用隐藏默认值 | 缺失 | `skill_runner.py` 把超时/不可执行落成 `job.status='skipped'`（把未知改判为跳过）；无幂等键存储、无 `operation-reconcile-required` 通道 |
| HR-15 | 工作流须给执行入口 + 权威状态查询 + 受控取消；同幂等键不重跑；停跑拆 `run_stop_state` 与 `quota_settlement_state` 双事实（`D08-08`） | 缺失 | 查询有形状但 `workflow_runs`/`jobs` 0 行；无受控取消端点（PATCH 只能写 failed）；`run.id` 为 String(36) UUID，不符 `R[0-9A-Z]{9}`；无 Credits/quota |
| HR-16 | 工作流包体六件（版本化 Playbook DAG / 输入产物 Schema / 步骤依赖与超时 / 执行权威方 / 状态映射表 / 停止条件），引用不得断链 | 缺失 | 六件全缺（见 §1.1）；四套表示互不校验；184 处 `CATALOG_UNASSIGNED` 断链面 |
| HR-17 | 模板须带可执行作业方法（对齐 PRD Part F 117 工作项 `W-x.y-zz` 与 A/B/C/D 证据分级），只有 STG 门禁不合格 | 部分满足 | 方法存量在技能层（259 SKILL.md / 74 typed / 168 structured triggers / 184 negative triggers）；`presets/playbooks/*.md` 的「交接关系」是 3 行散文；无工作项 ID、无证据分级 |
| HR-18 | `declared_supply_state` 与 `runtime_gate_state` 严格解耦；未过 ORV 一律 preparing；运行前实时过 GATE-RUN-7D 七维 | **冲突** | 单布尔族（`installable`/`trust=verified`/`peerStatus=ok`/`eval_badge`）把四件事混为一谈；生产 251 vs 本地 259 的差异被忽略而非当作 runtime 证据 |

### 2.3 六类资产与技能面（HR-19..30）

| 项 | 要求要点 | 状态 | 差距 |
|---|---|---|---|
| HR-19 | workbench 最小件：版本化成果引用 + 状态通知 + 断连对账 + `manual_handoff` + D07 独立复核 | 缺失 | 本仓只有内部精炼台（`api/refinery.py` + ADR-0004，自述「只能看、不能炼、不能发」）；catalog `kind` 无 workbench。判定：整类 `not_applicable`，不为凑六类改造内部台 |
| HR-20 | 零凭据深跳转（只传 `matter_ref`/计划编码/一次性票据；受控 HTTPS 白名单；TokenVault 句柄） | 缺失 | 无 matter_ref 概念、无受控源白名单；凭据经 `core/config.py` Settings，`WF/.env.example` 存在；适配器是否落日志/落库本轮未逐行核验（列为待查） |
| HR-21 | SKILL.md Frontmatter 必填 7 字段（含 applicable_scopes / required_knowledge_tiers / required_calculators / permission_ceiling）+ 代表任务与反例 | **冲突** | 7 必填中 4 项各 0/259；本仓规范源是 `docs/universal-skill-schema.md`（另一套必填集）；正例/hard_negative 件已在 `eval/routing-bench-parts/` 属少数达标项 |
| HR-22 | 本地原子挂载：隔离目录校验摘要/净室/权限边界后原子落盘；在途运行锁定方法版本 | 部分满足 | 摘要与沙盒件已具备（`market_compiler` 不变量、`skill_sandbox` AST、`s5_contract_harness` 网络硬阻断）；缺目标挂载协议与运行期版本快照 |
| HR-23 | 四类计算（毛利/保本 ROAS、头程材积重与阶梯运费、Listing 硬合规阈值、1688 阶梯 TCO）100% 走纯函数核算器，DecimalString，禁浮点 | 缺失 | 全仓无 `calc-*` 核算器与 `formula_version`；`_shared/ecom_kpi.py` 全走 pandas 浮点。soul 侧同类现状也仅 1 个（Sanbao `instant-clipper-calc.ts`）⇒ 双方共同缺口 |
| HR-24 | 缺依据弃权：`INDETERMINATE_MISSING_INPUT` / `SAMPLE_INSUFFICIENT` / verdict 三态 / `missing_fields≥1` 且 `outputs=null` | 部分满足 | 只有散文约束（playbook「质量门」）与路由 clarify；74 条 typed schema 未强制三态形状 ⇒ 无法被 consumer test 断言 |
| HR-25 | 五类一票否决（安全/租户隔离/净室合规/核算绑定/缺依据弃权）100%，且禁把 D-60 的 80% 外推为六类通用百分比 | 部分满足 | 覆盖 2/5；且本仓现存 `quality_doctor` ≥85/≥70 与 lifecycle 晋升 ≥85 门槛正撞「不设六类统一百分比」 |
| HR-26 | 账务失败闭合：缺 `X-Billing-Account` 400 / 跨主体 403 / 静默建档限流 429 | 缺失 | 属 Store 与企业控制面（Wave 3 才强制）；本仓只有 `workspace_id` 雏形、无 account/billing 实体 ⇒ 建议映射件记 `not_applicable` + 理由，禁自实现平行账务 |
| HR-27 | 工具服务副作用：稳定 Idempotency-Key（409）+ 权威对账；`readOnlyHint` 不替代服务端校验；撤权即时传播 | 缺失 | 3 个只读适配器是本仓唯一可直接晋升 tool_service 的实物，但既不在 catalog 也不在 registry，完全无身份；须显式声明「无外部写副作用」而非默认 |
| HR-28 | `.sagepack` 只读归档 + manifest 8 字段 + 离线 Ed25519 信封 + `integrity-failed` | 缺失 | 全仓 0；知识以 `skills/*/references/` 明文 + `core_skills_library/`（定位为不可路由资料库）存在；改造成本最高且对端无远程通道 ⇒ 本周期不申报 |
| HR-29 | K0–K8 来源等级 + 半衰期降级 + 六层 ownershipScope + 禁跨市场规则外推 | 缺失 | 自有目录 0 处 K 级（147 命中全在 `WF/sources/paper2skills/` 外部素材）；合规类 skill（如 `ecommerce-gdpr-compliance`）无市场维度守卫 ⇒ 可直接判负的安全面 |
| HR-30 | 扩展包五契约（SHA-256 / `sage_host_semver_range` / 显式贡献点 / 最小权限沙箱 / 可逆边界） | 缺失 | 无扩展形态；唯一相关 `min_sanbao_version=1.0.0` 与现网 0.2.6 互斥（按其过滤会使 259 条整体判不兼容）⇒ 不申报但必须回改口径 |

### 2.4 治理、证据与授权面（HR-31..56）

| 项 | 要求要点 | 状态 | 差距 |
|---|---|---|---|
| HR-31 | 六动作退出矩阵（标准 §3.6，D-65）：disable/unbind/revoke/uninstall/release/archive_or_purge 分别可触发·确认·留痕 + `#WO-*` 引用计数锁 | 缺失 | 本仓「退役」= 移目录 + 改 status 单动作（`docs/workflows/skill-lifecycle-workflow.md`）；依赖闭包起点（registry `relationships` + 84 条归一化边）存在但 184 节点未归图 |
| HR-32 | 卖家面按 18 条正则闭表服务端物理剥离；三处实现 `(rule_id,pattern,ignorecase)` 序列全等 | **冲突** | 最高危：本仓 5 条禁词全为宿主品牌，与 soul 18 条零交集，且 catalog **主动暴露** `experts`/`recommended_experts`（本稿实测 259 条中 **143 条含 `AGT-数字`**、8 条含 `MGT-数字`；上游综述记 144 条，以本稿复算值为准）、`scenario_key=d-traffic`、`sanbao_alias`；`presets/experts/`、`presets/playbooks/` 整目录以治理 ID 命名 |
| HR-33 | CatalogRecord 16 必填 + declarations 7 维条件闭合 + ObjectRef 三元键 | 缺失 | `.skill-meta/manifest.yaml` 仅 name/version/complexity/status[/created_at]，完整 I/O 契约只存在于生成的 registry ⇒ 必须二选一（扩 manifest 改源 vs 让 registry 承担登记真源） |
| HR-34 | 发布需证据：`SchemeRelease.evidence_refs ≥1`；CapabilityRecord 7 必填；DependencyGroup | 部分满足 | 有证据文件但不可引用：`with_eval_reports` 仅 23/259（8.9%）、`with_automated_tests` 75；无 ObjectRef 寻址、无 SchemeRelease |
| HR-35 | M0→M4 禁跳级；M0 卡严禁上架或绑槽；云端证据上限锁 M2 | 部分满足 | 阶梯形状对（`under_review_skill/ → skills/ → archive/` + 六道门禁）但语义标尺不通：under_review 混了 M0 与 M1；`trust=verified`/`eval_badge` 有被读成 M4 的风险 |
| HR-36 | 四类合成夹具（正常/缺证阻断/越界拒答/并发幂等）按职责槽交付，硬门 100% + 功能 ≥80%，费用上限 0 | 部分满足 | 夹具存量可观（`layout/benchmarks/voc-comment-analysis-fixtures.yaml`、`eval/synthetic{,-v2}/`、`tests/fixtures/momcozy/`、`s5_contract_harness` 两类负例、`xpert_eval_harness` BudgetLock）；缺并发幂等夹具；夹具按技能而非 duty_slot 组织 |
| HR-37 | 双层台账分域：M2 只写云端 0002 三张 Append-Only 表，绝不写企业 `CompetencyEvidence` | 缺失 | 见 §1.2 空表；无 0002 写入件；分域问题在落库之前无从谈起 |
| HR-38 | 证据红线：禁概念卡/LLM 标签/卡片数/UI 截图/Mock/口头确认代替实跑 | 部分满足 | 治理脚本方向高度契合（`sync_runtime_registry.py` 不从正文推断、`validate_voc_execution_review.py` 拒绝 label 假晋升），但自身 `assess_s5` 与 enforcer grep 是同型缺陷 |
| HR-39 | 四本账分立（技术接入/专业交付/上架发布/经营结果），任一通过不推导其余；未知不补成功 | **冲突** | `WF/CLAUDE.md` 并列 259 Skills / 72 entrypoints / 262 node rows / 53 席；catalog 用同族布尔表达复合状态；backlog 用「生产可用 6 / 功能完整未验证 3 / …」五档（接近但未对齐四账） |
| HR-40 | 六组最小交付材料（身份来源/适配映射/输入交付/接入生命周期/用例证据/支持责任），不适用项给结构化理由 | 部分满足 | 6 组中 ②④⑥ 全缺、①③⑤ 不完整（① source 仅 52/259 且无 SPDX；⑤ 无 D-76 冻结与被测版本标注） |
| HR-41 | 六联单 + §4.2 实测登记（冻结被测版本 + OperatingScope 快照哈希 + GATE 向量 + formula_version + `stream_digest` + 独立复跑日志） | 缺失 | 六联单第 2/4/5/6 联全无；`RG-01..07`、`W01/SK02` 场景 ID、`stream_digest` 本仓 0 引用 |
| HR-42 | 四方签认 D-77：producer ≠ verifier ≠ publisher，不采信纯自测报告，8 必填写入 `acceptance-ledger.v1` | 缺失 | 0 份签认件；现实是同一 AI 会话既制作又自测又宣布 gate 全绿，正落在禁止项上；追踪载体是 GitHub issue（#40/#42/#43）而非签认账本 |
| HR-43 | 波次服从：Wave 2 只允许已接执行器 6 条经 ORV 进受控沙盒；扩容顺序挂 `store_workflow_status --review-number ORV-*` | **冲突** | 把 8 条 `workflow-*` 推进对外 feed 属「点亮」性质且这 8 条本身不合格（HR-16）；`min_sanbao_version=1.0.0` 未回改 |
| HR-44 | D-76 冻结基线（Sage `d8b04e2`/0.2.11 + Store main `abc5ce6`、2 合成租户、TEST-01..03、4 角色、DR-01..17、先跑 8 场景） | 缺失 | 本仓无任何对两 commit 的引用；`check_sanbao_contract_snapshot.py` 只锁 Sanbao 侧 2 份快照；无多角色夹具 ⇒ 跨租户/撤权负例无从构造 |
| HR-45 | 组合层统计纪律：只承诺被实测证据覆盖的组件版本集合 + 构建 + 环境 + OperatingScope + 必选依赖闭包；禁跨层相加（CON-01） | **冲突** | 无防混算机制且分母已漂移（bench 249 vs catalog 259）；`presets/assembly-index.json` 把 experts 与 skills 同层并列；建议的 `scripts/sync_docs_scale.py` 实测不存在 |
| HR-46 | 首链必需集不得扩张：仅 3 条 Store 工作流 + Shopify 只读连接；100+ 候选只进候选台账 | 缺失 | 本仓不可主张任何必需位；应以 supporting 提交 VOC 四家族（`cbec-customer-voice-analyzer` / `da-voc-sentiment-analyzer` / `voc-single-post-intelligence-mining` / `da-social-sentiment-tracker`，唯一有字段级执行报告的家族，已进 gate 第 19-22 项）并披露「非 Store 工作流」 |
| HR-47 | 无归属不生产：每条新资产显式声明 `seat_id` + `duty_slot_id`；无归属者只进候选台账 | 部分满足 | 归属存在但是单向 prose（`presets/experts/AGT-006.md` 列 15 条技能 + pending_supply 段）；反向索引不存在；无 CapabilityCandidate 台账文件 |
| HR-48 | 定位纪律：一律先作候选供给层登记，证据态不因来源数量上调；标准成文不改变 108/优先级/证据态 | **冲突** | 本仓对外表述已含过量暗示：README「independent engineering repository」、CLAUDE「complete closed-loop workflow」、catalog `trust=verified`、backlog「生产可用」，而 typed 仅 74/259、eval 仅 23/259 |
| HR-49 | 逐能力映射台账：与 108 能力 ID 一一对应（candidate/supporting/context/none 四选一）+ 可定位指针 + 路径与 SHA 可复核 | 缺失 | `WF/docs/reviews/capability-map-and-backlog-20261214.md`（status=stable、updated 12-20）全文对 `D01-01..D10-12` 形态 ID **0 命中**，BVS-/CVS-/OperatingScope 各 0；本仓无 D 编号词表可 join |
| HR-50 | 12 项业务参数不得臆造：可注入 + 缺失即阻塞依赖该参数的操作 | 部分满足 | 有 Settings/docker-compose 雏形与唯一硬门（xpert 预算区间），但现行做法是缺参数走默认值，与 soul 要求相反 |
| HR-51 | 事项绑定三则（不重跑/零加价/独立接收人）；工单完成 ≠ 经营达标（CON-06）；报告交付 ≠ 结果复核（D-57） | 缺失 | 无 matter 概念；属 Sage/Store 侧 ⇒ 须显式声明「只交方法与产物，不交经营达标结论」；`run.id` 格式需兼容映射 |
| HR-52 | 契约列车四步锁步（灵魂仓立宪重锁 → 双仓同步 Pin 跑绿 consumer → 云端 Expand-Only 滚动 → 桌面公证切流）；未知枚举一律 Fail-Closed | 部分满足 | 有第①步语义等价物（人工裁决重打快照）但无 pin 产物；**无 alembic/migrations 目录** ⇒ Expand-Only 纪律缺；对未知值的方向是「不授权」而非「拒收」 |
| HR-53 | 双端 consumer test 三类断言（枚举精确相等 / 摘要可复算 / 资产真实可运行）；契约目录缺失须显式 skip 并打印原因 | 缺失 | 三类 0 具具备；且门禁地基本身 fail-open（`gate.py` 条件步骤、CI 从不引用 gate.py、72 份 `test_s5_contract.py` 挂载计数 0）⇒ 先修 fail-open，否则 consumer test 无牙齿 |
| HR-54 | 证据分级汇报：区分「Schema/夹具对账通过」「consumer test 通过」「真实生产接入通过」三级；planned/not_registered 不得展示为可用 | **冲突** | 本仓自身权威文档与代码矛盾（81-skill 口径 vs registry 259/74/72），读者会把任一端当结论；S0-S6 与 M 级/四本账无映射尺子 |
| HR-55 | 本仓最小改造起点 ①补四连接键 ②声明 engine_interface_version ③显式 permission_tier/required ④仓根 contracts-pin ⑤接 18 禁词并 CI 比对 | 部分满足 | ①②⑤ 完全未启动（四键 0 命中），③ 半启动（`required_connectors`/三摘要/`has_executable_script` 现成，缺 tier/required），④ 有落点无产物。依赖顺序 **④ → ① → ⑤ → ② → ③** |
| HR-56 | 授权边界：不授予改下游源码/发布/经营动作权限；上限 M1-M2；本仓身份（第七仓 / 并入 P 候选池 / Store registry 上游）须先由新决策裁定 | **冲突** | 本仓自称 independent 且 `docs/migration/2026-12-07-…` 明写运行与治理不依赖兄弟目录，而 soul 六仓盘点不含本仓、正式层已复核为 candidate 归零 + `not_in_selected_matrix`（见 §0.5）⇒ 方案第一步必须是角色确权提案 |

### 2.5 六类资产检查单覆盖（A..F）与量级判定

| 类 | 检查单要点 | 状态 | 结论 |
|---|---|---|---|
| A `workflow`(E89) | 包体六件 + 执行入口/权威查询/受控取消 + automation_slot + 状态解耦 + `D08-08` 双事实 + W01-W03 正反例 + 引用建卡 | **冲突** | **整类判定不可供给**；最小动作 = 裁决单一真源 + 分型（document 永久 `summary_only` vs executable 受 S5+handoff 门）+ 8 条从对外 feed 摘出 |
| B `workbench`(E90) | 交付物清单 + 上下文 Schema + 受控源白名单 + 版本化产物引用 + 零凭据深跳 + D07 复核台账 + WB01-03 | 缺失 | 整类 `not_applicable` + 结构化理由；内部精炼台与卖家工作台不同物种 |
| C `skill`(E91) | SKILL.md + 7 必填 + 脚本可选 + 代表任务与反例 + 四核算绑定 + 原子挂载 + M0-M4 + SK01-02 | 部分满足 | **本仓最强面**：缺口集中在 4 个 Frontmatter 字段、核算绑定、`permission_ceiling`、M 级标注；结构/契约/负向测试/沙盒已达标甚至超过 soul 现状 |
| D `knowledge_base`(E92) | `.sagepack` + manifest 8 字段 + Ed25519 + K0-K8 + 半衰期 + 六层 ownershipScope + 跨市场外推阻断 + KB01-04 | 缺失 | 本周期不申报；`references/` 并入 skill bundle（受 ≤16 文件 / 262,144 字符约束），在 `limitations` 披露无签名与无时效 |
| E `extension_package`(E93) | 五契约 + 四件事独立记录 + `pending`+`HOST_RESTART_REQUIRED` + XP01-03 | 缺失 | 不申报；但 `min_sanbao_version` 必须改兼容区间并回改数值（否则 259 条整体判不兼容，这是与 extension 无关却由同类字段引发的现实故障面） |
| F `tool_service`(E94) | TokenVault 句柄 + 版本化工具目录 + 逐工具 I/O 与动作权限 Schema + 错误查询契约 + 超时与对账 + 幂等 409 + read_only 封顶 + 即时撤权 + TS01-03 | 缺失 | 3 个只读适配器是最易落地候选（天然满足 read_only 上界），但须先给身份与逐工具声明，且 soul 拦停项记「adapters 默认 mock，MOCK 不得作经营证据」 |
| 量级判定 | 可晋升 vs 需重做 | 部分满足 | 见第 7 节 A/B/C/D 四档（无一档以 workflow 类晋升） |

## 3. 冲突裁决

来源：`gap-matrix.json.conflicts`（12 条）+ 双视角校验的 4 条 refuted / 1 条 uncertain 修正。裁决原则三条：**(a) 语义归 soul，本仓只出映射，不出第二套定义；(b) 本仓自身的内部不自等先自修，不等 soul 裁决；(c) 已作废项不再列为待办。**

### C1 席位 ID 体系：`MGT-*`/`AGT-*` vs 本仓 skill name —— 上游初判需纠偏

`[事实]` 初判把它当命名冲突是错的。实测 `WF/presets/experts/` 的 53 个文件名恰为 `AGT-001..AGT-050` + `MGT-001..003`，与 soul `seat_id_pattern` **同集**；`AGT-006.md` 首行「消费者需求与VOC研究（AGT-006）」+ 别名「听澜」、`AGT-023` 「自航」、`AGT-030`「叙事」与 `SOUL/docs/contracts/bindings/seat-bindings.v1.json` 的 display_name/role **逐字一致**；`WF/presets/assembly-index.json` 直接以 `MGT-001/MGT-002` 为 JSON 键。
**裁决**：这是「有 ID 无字段」，不是 ID 体系冲突 —— 缺的是机读 `seat_id` 字段、`duty_slot_ids`（`SKILL-AGT-xxx-NN` 形态，本仓 grep 全 0）与正则校验。真正断裂的是 **workflow slug 空间**（soul 6 条 runnable slug 本仓 0 命中；本仓 `wf-*` 与 `routing.py` 4 模板互不同名；`VOA/` 的 `wf-a..wf-y` 同前缀异语义）。
**处置**：资产主键一律采用 soul 的 slug 正则命名空间（`^[A-Za-z0-9][A-Za-z0-9._-]{0,127}$`）；本仓 `wf-a..wf-h` 与 `routing.py` 的 4 个 id 降级为**内部 family 别名**并加 `internal_only=true`，禁止出现在任何对外 feed。编号隔离沿用 soul 2026-12-20 已裁规则：外源自有编号带仓前缀进映射层（`sage_workflow:wf-b`），无前缀的 `D01..D10` 为 Sage 唯一权威域标识。

### C2 状态机口径：三套本仓枚举 vs 契约三套闭表

`[事实]` 正确口径（覆盖上游综述的「Receipt 四态」误写）：**分项 ItemState 四态** `succeeded|failed|pending|unknown`（枚举内确无 `staged`；需宿主重启的扩展包必须诚实报 `pending` + `reason_code=HOST_RESTART_REQUIRED`）；**回执整体 ReceiptOverallState 五态**（再加 `partial_blocked`）；**计划 PlanState 六活跃态 + expired**（`issued|claimed_pending|succeeded|partial_blocked|failed|superseded`，超时未认领单列 `expired`）。必选（`dependency_tier=all` 或 `required:true`）组件未全绿即整单强制 `partial_blocked`（409 `access-plan-partial-blocked`），`retain_safe_components=true` 不得解锁，终态锁定 `PLAN_ALREADY_FINALIZED`。散文标准 §1.1 第 4 点把「计划与回执聚合态」合并写成 6 态，与 schema 的 5 值整体态不完全一致 —— 本方案一律以 schema 为准，并在映射件里标注该散文差异待 soul 收敛。
`[事实]` 本仓三套彼此也不自等：`WF/src/backend/app/api/workspaces.py:246 {draft,running,completed,failed}` + `models/workspace.py:65` Job 默认 pending + `models/refinery.py:75` gate `pass|warn|fail|running|pending`。
**裁决**：**不重命名本仓内部枚举**（避免未请求的大重构），改为新增**四张「原状态 → 契约态」映射表**（run / job / gate-run / 计划）作为工作流包体第六件，consumer test 断言 ORM choices 与映射表穷举相等。三条硬规则：`completed` 不得映射为任何经营达标语义（CON-06 已判 `accepted→completed` 为 P0 缺陷）；`skipped` 是未知态的错误改判，必须新增 `unknown` + `operation-reconcile-required`；`partial_blocked/superseded/expired` 由投影层派生，不自创第四套枚举。

### C3 证据态：`IMPL-*` vs `S0-S6` vs `M0-M4` vs 四本账 —— 五套口径无尺子

`[事实]` 五套并存：本仓 S0-S6 + L0/L1/L2（`WF/docs/architecture/skill-graph-s0-s6-assessment.md`，assessment_date 2026-12-20）；soul 108 能力矩阵六级 IMPL-GATE 8 / IMPL-PART 27 / SPEC-ONLY 6 / DESIGN 39 / **METHOD 0** / GAP 28；M0-M4 净室阶梯；四本账；soul §4.2 四级复验结论。
**裁决**：本仓对外**只声明 M0-M2 区间 + S/L 双标**，映射表交 soul 裁决并立 D-NN；裁决前所有对外读数强制附注「S/L 级不等于 M 级」。单向投影默认值（`[推断]`，待 soul 确认）：`S0-S2 → M0-M1`；`S3-S5`（typed + policy + 负向执行测试）→ `M2` 的**必要非充分**条件；`S6 → 本仓永不主张`；本仓最高只自授 `IMPL-PART`，`IMPL-GATE` 归 Sage 内核。
`[事实]` 悬空点：soul 定义了 `METHOD` 却在 108 行矩阵中使用 0 次，而本仓 259 份方法资产正是该形态 ⇒ 归 DESIGN/METHOD/GAP 由 soul 裁；未裁前一律按 `M1|explicit_gap` 处置（进决策点 5）。

### C4 版本 pin：`contracts-pin.json` 逐文件 SHA-256 vs 本仓现行摘要体系

`[事实]` soul 侧是逐文件 SHA-256 + `pin_state=pinned`，consumer 侧（`Sage-2.0`、`Sage`）另带 `consumer`/`soul_repo`/`soul_commit`/`soul_pin_sha256`/`updated_at`；本仓现行是 registry `sources.digests`（5 个源 SHA）+ catalog `catalog_sha256`/`compiled_md_sha256`/`source_skill_sha256` + `WF/scripts/check_sanbao_contract_snapshot.py` 的「人工裁决后重打快照，编译器不自行跟随」。全仓无任何 contracts-pin 文件、无 `docs/contracts/` 目录。
**裁决**：**两套摘要体系各管各层、不合并成同一字段** —— soul 契约层用新增仓根 `contracts-pin.json`（本仓作第 4 份 consumer 身份，`consumer=sage_workflow`），本仓内容层沿用现摘要。校验器复用同文件的 fail-closed 语义，walk 时须显式排除 `README.md` / `contracts-pin.json` / `.DS_Store`（实测 soul `docs/contracts` = 21 文件 = 18 受锁件 + 该三者），否则「100% 覆盖」永远对不上。**前置**：本仓在 soul 正式层是「外源池成员、非产品仓、不受 `docs/contracts/` 契约 pin 约束」（§0.5）⇒ consumer 身份本身需 soul 裁决（决策点 1），但 pin 件与校验器不依赖裁决即可先落。

### C5 SKILL.md Frontmatter 双规范

`[事实]` 本仓必填 name/description/complexity（259/259）+ `compatibility` 251 + `when_not_to_use` 184 + `triggers` 168；soul §2.3 必填 7 项含 `applicable_scopes`/`required_knowledge_tiers`/`required_calculators`/`permission_ceiling: read_only`（本仓四项各 0/259）。且 `WF/docs/universal-skill-schema.md:323` 定义 `network_access = denied|restricted|allowed`，与 `permission_ceiling: read_only` 上界和 `WF/skills/_shared/s5_contract_harness.py` 期望集合（不含 allowed）三处互相矛盾。
**裁决**：soul 明令「不得伪造第二套注册表」⇒ 只能二选一，**推荐映射层优先**：四个缺失字段先落 `layout/capability_supply_map.csv` 的台账列，不动 `docs/universal-skill-schema.md`，除非拿到 soul 裁决要求正式升版。**但 `allowed` 的三处内部不自等是本仓自己的债，立即自修**（去掉 `allowed` 或改名），不需 soul 裁决；注意该改动会改变 185 条 `unknown` 的晋升路径，需确认。

### C6 卖家面脱敏方向相反（最高危冲突）

`[事实]` 本仓唯一禁词集 `WF/skills/_shared/market_compiler.py:132` = 5 条宿主品牌（DeepSeek Harness / 环境说明（DSH）/ `~/点dsh/` / `dsh plugin add` / `dsh-chinese-skill-patch`）；soul `sage-d04-05-seller-sanitization-v1.json` = 18 条 `RULE-*`（`RULE-DOMAIN-CODE`/`RULE-SPECIALIST-SEAT-ID`/`RULE-MANAGEMENT-SEAT-ID`/`RULE-DUTY-SLOT-ID`/`RULE-KNOWLEDGE-TIER`/`RULE-BVS-CODE`/`RULE-CVS-CODE`/`RULE-WORK-PACKAGE`/`RULE-UNIFIED-DECISION-ID`/`RULE-ARCHITECTURE-GAP-ID`/`RULE-REAL-ASIN-LITERAL`/`RULE-CLEANROOM-RED-SOURCE`/`RULE-INTERNAL-SOURCE-REPO`/`RULE-LEGACY-AGENT-BRAND` 等），**零交集**，且本仓方向相反 —— catalog 每条主动带 `experts`/`recommended_experts`（本稿实测 259 条中 143 条含 `AGT-数字`、8 条含 `MGT-数字`；上游综述写 144 条）、`scenario_key=d-traffic`、`sanbao_alias`。
**裁决**：对外 feed 与 `/market` 一律过 soul 18 规则，**服务端物理剥离**（`enforcement_mode` 原文即 `server_side_physical_strip_and_ci_gate`，不是 UI 隐藏）；本仓 5 条保留为「宿主品牌补充集」；`presets/experts/`、`presets/playbooks/` 的治理 ID 命名锁在内部层，对外走 alias 或剥离；CI 逐条比对 `(rule_id, pattern, ignorecase)` 三元组序列全等，漂移即 FAIL。
`[事实]` 纠偏一条：`scenario_key` 的小写 `d-traffic`/`a-market` 实测**不命中** soul `RULE-DOMAIN-CODE`（该正则匹配大写 `D01..D10`）⇒ 剥离清单须按实测命中集来列，不能按字段名猜测；此项写进映射件的纠偏记录。

### C7 目录可见性与供给态

`[事实]` 本地 catalog 已含 8 条 `kind=workflow` 且 `installable=true`，而 soul 判「steps 全 0，一条都不合格、不得进 AccessPlan」，叠加 Wave 1（2026-12-18 封版）「不得点亮任何供给」与 `min_sanbao_version=1.0.0` vs 现网 0.2.6 互斥。
**裁决**：这 8 条立即在 feed 侧标 `store_registry_state=not_registered` + `declared_supply_state=preparing` 并从对外可见集摘出（本地台账行数不变）；引入 `declared_supply_state`（静态）与 `runtime_gate_state`（实时）双列物理分立，禁止 `installable`/`trust` 单布尔充当供给态；`min_sanbao_version` 改兼容区间口径并回改；`lru_cache(maxsize=1)` 改为按 `catalog_sha256` 失效。

### C8 台账分域与空表判负

`[事实]` `WF/data/lute_starlink.db` 15 表中 14 表 0 行；soul 要求 M2 凭证写云端 `Sage-2.0 desktop_governance.0002_ud04_capability_ledger` 三张 Append-Only 表，且「契约目录不构成生产运行证据、不授予修改下游源码/发布/经营动作权限」。
**裁决**：本仓**只承担供给侧技术台账**，绝不镜像企业 `CompetencyEvidence`；先把**一次真实准入运行**落库留痕（`skill_submissions/skill_revisions/skill_gate_runs/skill_rule_ledgers/skill_routing_cases/workflow_runs/jobs` 全部 > 0），再谈分域；catalog 的 `trust=verified` 与 `eval_badge` 口径降级为 M0-M2 自测。落库须先决定持久 DB 归属与脱敏（真实准入数据含候选品牌词与私有上下文），否则会把噪声写进留痕。

### C9 签认主体缺位

`[事实]` soul D-77 要求 producer ≠ verifier ≠ publisher、同一版本制作/接入方不得与独立验收方同人或**同 AI 会话**、不采信纯自测报告、8 必填（role/signer/authority_basis/subject_sha256/scope/signed_at/conflict_declaration/evidence_refs）写入 `acceptance-ledger.v1`；本仓现状是 `python3 scripts/gate.py --full` 全绿即由同一会话宣布结论，0 份签认件（追踪载体是 GitHub issue #40/#42/#43）。
**裁决**：本方案提供的是**载体，不是达成**。所有现存结论批量降级标注「自测级 · 证据上限 M2 · 未经独立验收」（这是台账必填值，不是免责声明）；签认件先落 8 字段空位，`signer(producer) == signer(verifier)` 即 gate FAIL；真人具名缺位前不得产生任何「已通过 Sage 接入验收」声明。soul 侧占位为制作 周健 / 独立验收 李梁；分批规划稿同时记录「Sage-2.0 评审台 `is_staff` 实名数量本轮未核」⇒ 评审力量本身是对端未知项。

### C10 统计分母跨层混算（CON-01 违例）

`[事实]` `WF/CLAUDE.md`/`README.md` 并列叙述 259 skills / 53 experts bridged / 262 node rows / 84 edges / 17 routes / 72 entrypoints；`presets/assembly-index.json` 把 experts 与 skills 同层并列；`eval/routing-bench.json` `n_skills=249`（generated_at 2026-12-07）落后 catalog 259 共 10 条，尽管提交 `b5231b07` 声称已 reanchor；backlog §6 风险 1 自认「每次技能晋升都要人肉追改数字」，建议的 `scripts/sync_docs_scale.py` 实测不存在。
**裁决**：先修分母一致性并落 `WF/scripts/sync_docs_scale.py` **进 gate**（单一口径源出 README / CLAUDE / backlog / S0-S6 四件）；组合层（`expert_template`/`industry_bundle`）统计一律附**覆盖表**而非资产求和；本仓自身不得引入第六类计数口径。另注意 `CATALOG_UNASSIGNED` 计数在三处已漂移（backlog 正文 176 / CLAUDE.md 184 / S0-S6 文档 7）⇒ 以 registry 重算为唯一值，其余三处由生成器写入。

### C11 副本双真源 —— **已作废，不作为待办**

`[事实]` 三方案与 gap-matrix 冲突 11 均要求回收 `/Users/pray/project/QoderWork/sage_workflow`。按本仓 `7ca9a4ee`（`WF/docs/reviews/capability-map-and-backlog-20261214.md` §0.1、§5）与校验代理实测：该目录全盘不存在（find 与 mdfind 无命中），git 历史从未含 ADR-0006..0025，**回收项已正式作废**。
**裁决**：本方案删除该 WP，不再产生任何回收动作；仅保留一条纪律：若将来出现同仓名副本，先做 provenance 标记再动字段。

### C12 「自动化」桶与 `enabled`/`partial_blocked` 联动缺位

`[事实]` soul 规定 workflow 仅当接入计划 `automation_slot=true` 才在「自动化」桶生成引用且默认 `enabled:false`，并受 `partial_blocked` 联动硬锁；而 soul 侧同时记录 Store 的 `_SANBAO_BUCKET_MAP` 现仅覆盖 4 桶、自动化桶落地时点与签发人未定。本仓完全无 enabled 开关概念（185 条 `approval_required=null`）。
**裁决**：适配面本期**只落 4 桶**（工作流/专家/知识中心/扩展），自动化桶在台账与映射件里显式记「待裁决」，不得自行点亮、不得自行造 `enabled` 语义。

### C13 `workbench` vs `tool_service` 归口歧义（校验 uncertain 项）

`[事实]` soul 分批规划稿对 voc-workbench 同时写「资产类型 `workbench`(E90)、桌面归口『专家』」与「按 tool_service/MCP 描述符登记 M09」，而 `AssetKind` 中 `workbench` 与 `tool_service` 是**互斥枚举值**，属跨类混用，需作者澄清（该小节本身还是 soul 工作树未提交改动，HEAD `0ed2012` 尚无此段，存在时序风险）。
**裁决（本仓侧不受该歧义影响，但须立规矩）**：本仓无 workbench 实物，故 3 个适配器 `WF/src/backend/app/adapters/{amazon,reddit,youtube}.py` 一律按 `tool_service`(E94) 登记（`svc-collector-v1` 或 `mcp-v1` 语义接口），**不得借「M09 扩展中心」的登记位置之名把只读采集器混写成 workbench，也不得反过来把将来的内部台改造成 tool_service 凑数**；归口歧义作为讨论点回给 soul（第 9 节 D-P5）。

## 4. 目标架构

### 4.1 分层（单向数据流，禁止反向写入 soul）

`[事实]` 真源纪律（公理）：`SOUL/docs/contracts/`（18 份受锁文件）是契约唯一真源。本仓只产三类件 —— **投影**（从本仓源生成、`--check` 防漂移）、**pinned mirror**（从 soul 只读引入、带 `soul_commit` 与逐文件 SHA、校验等于 pin）、**映射规范件**（只描述本仓字段→契约字段的对应与不支持项，绝不重述契约正文、不新增枚举语义、不建第二套注册表）。

```
L5 发布面      market feed（同一台账的第二投影） + AccessPlan 输入件 + 对外可见性收口
L4 证据与签认  acceptance_ledger（8 字段） + 四本账分立列 + 上限 M2 硬断言 + 一次真实准入运行落库
L3 执行链      单一真源工作流建模 + 两类分型 + typed handoff + unknown/幂等 + 六动作退出
L2 兼容供给面  layout/capability_supply_map.csv（唯一 join 件）+ strict 投影 schema + seller_sanitizer
              + canonicalJson + soul consumer test（三类断言）
L1 能力目录    layout/soul_capability_reference.v1.json（108 能力/13 价值流/53 席/9 槽/18 规则，只读 pinned）
L0 契约锚      contracts-pin.json（仓根，第 4 份 consumer 形状）+ check_soul_contracts_pin.py（无条件进 gate）
```

**依赖顺序即实施顺序**：`L0 → L1 → L2 → L3 → L4 → L5`。`[推断]` 理由与 soul HR-55 自述一致（④ → ① → ⑤ → ② → ③）：先有 pin 才能校验字段，先有禁词才能对外投影，先有台账才谈点亮。

### 4.2 各层落点与关键设计

- **L0**：`WF/contracts-pin.json`（根级系统配置文件，与 `Sage-2.0`/`Sage` 侧同位置同格式，不违反 `WF/docs/repo-layout.md` 根目录纪律）+ `WF/scripts/check_soul_contracts_pin.py`（walk 要求 100% 覆盖、逐 SHA 精确、缺 soul 目录时**显式 skip 并打印原因**而非静默通过或误 FAIL，从 fail-open 翻到 fail-closed 不能翻成 fail-all）+ `WF/scripts/repin_soul_contracts.py`（人工裁决后重打快照，写 acceptance_ledger）。
- **L1**：`WF/layout/soul_capability_reference.v1.json` 从 soul 审计 §三表格机读解析（`^| \`Dxx-` 恰 108 行）+ 13 价值流（9 BVS + 4 CVS）+ 3 席 9 槽 + 冷启动 required `[5,5,6]` + 18 条脱敏规则，逐行带 soul 源路径锚点与 sha256。生成器只做 mirror 与断言，不写任何推断字段。本仓 259 skill / 8 wf / 3 adapter 一律挂到该轴下，**不反向定义能力，不改 108/116 分母**。
- **L2（核心）**：`WF/layout/capability_supply_map.csv` 一行一资产（首批 259 skill + 8 workflow 分型文档 + 3 tool_service = **270 行**），四条**正交不可合并**的列轴：
  - 身份轴：`slug` / `asset_kind`（六闭表）/ `pinned_version`（禁 latest）
  - 连接轴：`capability_id`（属 108 闭集或空 + `explicit_gap_reason`）/ `seat_ids` / `duty_slot_ids` / `sanbao_bucket` / `engine_interface_version` / `value_stream` / `dev10_package`
  - 供给态轴：`declared_supply_state`（静态）与 `runtime_gate_state`（实时）两列物理分立 + `store_registry_state`（首批一律 `not_registered`）
  - 证据轴：`evidence_grade`（对内 S/L 双标 + 对外 M 区间）/ `evidence_refs`（path+sha256+revision）/ `subject_sha256` / `signoff_state` / 四本账独立四列（技术接入 / 专业交付 / 上架发布 / 经营结果，任一 PASS 不推导其余）
  生成器 `WF/layout/scripts/sync_capability_supply_map.py` 沿用 `sync_runtime_registry.py` 的 **never-infers** 纪律（原文「Unknown declarations are never interpreted as permission」）：无声明即落 `not_registered`/`unclassified`，绝不从 SKILL.md 正文推断 `capability_id` 或 bucket。
- **L3**：单一真源 = `presets/workflows.json` 升 `preset-workflows.v2`（补 `stages[]`：`stageId/stageName/steps(有序)/next/condition/targetSkills/enterConditions/handoffConditions/timeoutPolicy/stopCondition`，形状对齐本仓已有提案 `WF/docs/product/sanbao-preset-catalog-rfc-v1.md` 的 `workflowStages`）；b/c/d 三套降为生成投影，由新脚本 `WF/layout/scripts/validate_workflow_single_source.py` 交叉校验（含成员技能名是否仍在 259 catalog 内）+ registry 新增 `workflow_class` 区分 `workflow-as-document` / `workflow-as-executable`。
- **L4**：`WF/layout/acceptance_ledger.csv`（8 字段，由 `scripts/record_acceptance.py` 从 gate 产物自动填 `subject_sha256`/`evidence_refs`，禁手填）+ gate 产物元数据写入**被测冻结三元组**（soul `Sage@d8b04e2` + `Store main@abc5ce6` + 本仓 `catalog_sha256`）。
- **L5**：market feed 只是 L2 的第二投影，不是主交付面。

### 4.3 为什么主供给面是「离线台账 + 草稿」而不是「feed 投递」

`[事实]` 对端真实约束：远程唯一走 `generic-skill-catalog-v1`（slice 5000 / TTL 5min / 每 kind 仅 1 个 active 源）；安装只物化**单文件**（SKILL.md ≤256KB、自包含 ≤60,000 UTF-16 码元、bundle ≤16 文件且总字符 ≤262,144）；远程 `skillFiles` 恒为单文件 ⇒ **72 个脚本入口经 feed 不落地**；专家维度无远程通道（53 席 design_only、`productionAuthorized=false`）；本仓自造的 `/v1/presets.json`、`/v1/experts/{id}/bundle.json`、`/v1/check-updates`、`/v1/install/{id}` 对端零引用。
`[事实]` soul 正式层对本仓的拦停记录里已写明「**产出无消费方、自造端点零调用方**」（`SOUL/docs/integration/sage-repo-contribution-pointer-stable.md` §`sage_workflow`）。
`[推断]` 故本方案把「新增 `/api/supply` 只读投影端点」从必备交付降级为**待指名消费者后再开**（见 §8.2 第 8 条与第 9 节 D-P6）：WP-13 的 `PlanItem`/`CatalogRecord` 投影 schema 与 consumer test 仍做，但以**离线校验件**形态交付；HTTP 端点只在 Store 明确承诺消费方时开。这是对三份原方案的主要偏离之一。

### 4.4 与灵魂仓 12-20 分批规划稿的对表结论

对表对象：`SOUL/drafts/analysis/analysis-capability-ingestion-batch-plan-draft-20261220.md`（status=draft、untracked、updated 2026-12-20）。**冲突处以灵魂仓为准**，逐条：

| # | 灵魂仓口径 | 与本方案的张力 | 对表结论 |
|---|---|---|---|
| T1 | 平台形态 = **CIG（能力接入与治理台）**，承载登记/适配/门禁编排/发布绑定/退出回收/验效分账六职责，红线「不建第二套专家目录、第二套事项执行、第二套 Store」 | 本仓若自称「能力输入后台」易被读成再造一个 CIG | **定位收缩**：本仓 = 供给侧的**生产与自检台**（产 candidate 包 + 六组材料 + 六联单的原料与自证），绑定/评审/签发/发布决策权全部保留在 soul 与 CIG，本仓不实现 CIG 的第 4/5/6 项职责 |
| T2 | 批次闸门：P1 = 10 快赢仓 + voc-workbench，**P2/P3/P4 必须待 P1 SOP 复盘冻结后启动**；本仓属 `not_in_selected_matrix`（52 仓之一），未入首批 18 包 | 本方案 WP 若主张进目录即违闸门 | 本方案只主张**与 P0 同级的元数据体检、本仓自证与治理改造**（不声称已进入 soul 的 P0 批次），不主张任何批次成员资格；对外投递一步挂起（D-P1） |
| T3 | 晋升前置：许可 / 内容剥离 / 数据范围三查 + **源版本冻结**，再按 D-61 同规格另立 D 编号 | 本仓 `adoption_status=not_decided`、`needs_license_review`（soul 侧记录；本仓根有 LICENSE，`WF/docs/repo-layout.md` 未记许可门） | WP-01 交付物含「许可门闭合 + 源修订冻结件」：本仓有完整 git，冻结 `HEAD` SHA + `catalog_sha256` 成本极低，这是相对其它外源仓的先发优势，也是 soul「缺 `source_revision` 不放行」的直接解药 |
| T4 | 编号隔离已裁（12-20）：外源自有 `Dxx` 一律带仓前缀进映射层 | 本仓 `wf-a..wf-h`、`D04` 域键、`scenario_key` 同形 | 沿用 C1 裁决：台账里本仓自有 ID 一律前缀化；无前缀 `D01..D10` 只作 soul 权威域引用 |
| T5 | 地基缺口 4b：**`capability-binding` 只覆盖 workflow(6)+tool_service(2)，`skill`/`knowledge_base`/`workbench`/`extension_package` 绑定条目为 0**，「paper_to_skills 给 53 席供 skill」当前无可机读绑定通道 | 本仓最强面恰是 skill 类（259/72），**当前无通道可绑** | 硬约束写入风险：本仓 skill 类供给的对外生效点不在本仓，必须等 soul 扩 binding schema；本仓侧动作照做（台账、契约、夹具、consumer test），并把它做成 soul 扩 schema 时可直接灌入的形态（WP-17） |
| T6 | 地基缺口 4b：**`GATE-ADM-7D` 七维名在 soul `CONTEXT.md` 与六类标准 §1.2 不一致**（拟议以 `CONTEXT.md` + M09 为真源，未获批） | 本仓映射件要引用七维，选哪套未定 | 本仓映射件**不得自选**：先按 `CONTEXT.md` 版本出草稿并显式标「待 soul 裁决」，两套差异项（依赖闭包披露 / 离线盲测 / 退出策略 vs 独立验收签认 / 租户授权）在裁决前并列记录（D-P5） |
| T7 | 地基缺口 4b：证据态 96 个自由文本值须先归一化到 5 个主值；卡层 `candidate` 161 边 vs 矩阵层 83 行差集未裁 | 本仓另有 S0-S6/L 级/M 级三套 | 本仓**并入**该归一化口径而非另立第六套：`evidence_grade` 列取值必须落在 soul 归一化后的主值集 + M 区间双标（见 §6.2） |
| T8 | 首批 SOP 七步（快照→三查→贡献边复核→资产映射→净室抽取→准入演练→复盘冻结），并明确「依 sage_workflow 教训：原卡 candidate 可被复核降级为 none」 | 本仓 11 条能力边复核后 candidate 归零 | 本方案的生命周期与门禁设计（§6）直接复用该七步作为供给侧工序，避免两边各写一套流程 |
| T9 | 灵魂仓 GATE_3 拦截任何 `D-(≥87)` 编号；本稿不新增 D 编号 | 本方案需要 soul 立身份决策 | 本仓侧**不得代 soul 编号**：身份提案只写「建议 soul 另立 D-NN（编号由 soul 门禁分配）」，本仓 ADR 继续用 `ADR-00xx` 且明文「不构成对端契约」（§6.6） |
| T10 | 评审力量未确认（Sage-2.0 评审台实备 `is_staff` 三名互异人数本轮未核） | 本仓签认链依赖对端 verifier | 列为风险 R-03：具名 verifier 缺位则全部产出永久锁「自测级」，本方案只提供载体 |

## 5. 工作包清单 WP-01..WP-20

### 5.0 波次口径与硬前提

- **W1** = soul Wave 1（2026-12-18 封版基线）：只允许契约对账、绑定登记准备、M0-M1 净室重写，**不得点亮任何供给**。
- **W2** = soul Wave 2：6 条工作流进受控沙盒 + 首批 `.sagepack`/`SKILL.md` + 四大核算器 + `RG-01..07` 回放，维持零人民币实扣与外部 `read_only`；准出含「2026-12-25 前 D-67 补签清零」。
- **W3** = soul Wave 3：多席位治理与 M2→M4，`X-Billing-Account` 强制上下文、连续 2 轮 M3 影子对照、`XT-01..04`。
- `[事实]` **D-74 硬前提**（`SOUL/docs/architecture/sage-decisions-native-agenticos-stable.md` §D-74）：首批 18 包不扩容、`access-plan`/`access-receipt` 契约先冻结、**桌面侧 AccessPlan 实现与宿主四态回执排在垂直切片 2**（与 `user-sentiment-analysis` 全链同波）、跨系统引用校验改用 D-73 绑定清单与 Sage 事项权威（不用纯正则）、**六类接入的宿主签认门在桌面实现前保持未闭合**。
  ⇒ 推论（写进每个包的验收语）：**本仓任何 WP 做完都不等于可上架**；宿主签认门未闭合期间，本仓产出的对外效力上限就是「候选台账 + 可对账草稿」。

### 5.1 工作包（W1 = 本仓自治，无需任何对端授权即可闭合）

**WP-01 身份确权提案 + 许可门与源版本冻结** `W1 · 纯文档，无代码风险`
- 目标：把「本仓 = 能力输入后台」从自我叙事变成 soul 可裁定的提案；同时补齐 soul 侧对本仓记录的三项前置（许可、内容剥离、数据范围三查 + 源版本冻结）。
- 交付物：① 身份三案对照件（第七仓 / 并入 `paper_to_skills` 候选池 / Store registry 上游数据源），每案列「可主张的对端口径 · 需 soul 新增的决策 · 本仓改动量」三列；② `WF/LICENSE` 与 catalog `license_ref`/`author` 由硬编码「Sage 官方精选」改为可寻址 maintainer 引用；③ 源版本冻结件（`git rev-parse HEAD` + `catalog_sha256` + registry `sources.digests` 三元组快照，写进 gate 产物）。
- 落点：`WF/drafts/analysis/`（提案）、`WF/docs/contracts/`（正式映射件目录，见 §5.3 落点裁决）、`WF/scripts/`。
- 验收：提案件三案齐全且不含任何「已确权」措辞；`grep` 确认 catalog 与对外件无「Sage 官方精选」硬编码；冻结件可被 gate 读取并出现在每次 gate 输出头部。
- 对齐：soul 对表结论 T2/T3/T9；**接住 HR-56（冲突）**。

**WP-02 门禁 fail-closed 化 + CI 单入口 + 挂载 72 份契约测试** `W1 · 其他一切 WP 的前置牙齿`
- 目标：消除「PASS 不可归因」。
- 交付物：`WF/scripts/gate.py:166-198` 的 `if path.is_file()` 条件步骤改「缺脚本即 FAIL」并打印缺失原因；`.github/workflows/ci.yml` 收敛为直接调用 `python3 scripts/gate.py --full`（删除手工复制的第二份命令清单）；72 份 `skills/*/tests/test_s5_contract.py` 由 glob 发现并挂进 gate 与 CI；新增 `WF/scripts/tests/test_gate_fail_closed.py`；gate 输出结构化产物（步骤名 + 被测摘要 + 时间戳）供台账引用。
- 落点：`WF/scripts/`、`WF/.github/workflows/`。
- 验收：临时改名 `scripts/build_workflow_skills.py` 后 `python3 scripts/gate.py` 退出码非 0 且输出含该步骤名；`grep -c gate.py .github/workflows/ci.yml` ≥ 1；gate 中 s5 执行条目数 == 磁盘文件数 72；**新挂载暴露的存量失败必须先修失败，不得放宽挂载**。
- 对齐：soul Wave 1；**接住 HR-53 的地基部分**（另见 WP-13）。预算：backend-pytest 已占 gate 约 78% 时长（213.58s / ~274s），挂载后本地时长可能翻倍 ⇒ 风险 R-04。

**WP-03 分母一致性 + 权威文档回写 + 自证器去虚** `W1`
- 目标：消除 CON-01 混算与本仓自己的「静态代理冒充行为证明」。
- 交付物：新建 `WF/scripts/sync_docs_scale.py`（单源生成 `README.md`/`CLAUDE.md`/`docs/reviews/capability-map-and-backlog-20261214.md`/`docs/architecture/skill-graph-s0-s6-assessment.md` 的能级数字，含 `--check` 并进 gate）；回写两份停在 2026-08-22 / 81-skill 口径的架构文档；`assess_s5` 改为遍历全部 72 个可执行入口并要求附负向执行测试，`find_registry_execution_enforcers` 从源码 token grep 改为行为断言；对外口径统一降级为「候选供给层 · 自测级 · 上限 M2」并逐条给分母（74/259、72/259、23/259）；四本账分立表述替代并列数字。
- 落点：`WF/scripts/`、`WF/docs/architecture/`、`WF/docs/reviews/`、`WF/layout/scripts/evaluate_skill_graph_scales.py`。
- 验收：`sync_docs_scale.py --check` 绿；人为改错 `CLAUDE.md` 一个数字后该步 FAIL；对外四件文档 `grep 生产可用` = 0 命中且 M 级注记 100% 命中；`assess_s5` 输出计数 == registry 实测值。
- 对齐：**接住 HR-45（冲突）、HR-54（冲突）、HR-48（冲突）、HR-39（冲突）、HR-38（部分）**。

**WP-04 contracts-pin 镜像 + fail-closed 校验器 + 重打快照纪律** `W1 · soul 明令允许的对账动作`
- 目标：本仓取得第 4 份 consumer 的物理形状（身份本身待 soul 裁定，件可先落）。
- 交付物：仓根 `WF/contracts-pin.json`（`pin_format=sage-contracts-pin-v1` + `consumer=sage_workflow` + `soul_repo`/`soul_commit`/`soul_pin_sha256`/`pin_state=pinned`/`updated_at`，18 条逐文件 SHA）；`WF/scripts/check_soul_contracts_pin.py`（100% 覆盖、逐 SHA 精确、排除 `README.md`/`contracts-pin.json`/`.DS_Store`；soul 目录缺失时**显式 skip 并打印原因**）；`WF/scripts/repin_soul_contracts.py`（人工裁决后重打快照并写 acceptance_ledger）；无条件步骤插入 gate；`WF/docs/repo-layout.md` 根目录矩阵补 `contracts-pin.json` 一行。
- 落点：`WF/`（仓根）、`WF/scripts/`、`WF/docs/repo-layout.md`。
- 验收：校验器条目数 == 18 且退出 0；篡改任一 `sha256` 一位必须 FAIL 并指名文件；新增未锁文件必须 FAIL；`soul_commit` 与目标 soul 工作树 HEAD 一致。
- 对齐：**接住 HR-08（部分）、HR-52（部分）、HR-55④**；C4 裁决落地。

**WP-05 soul 能力目录只读参考件（L1）** `W1`
- 目标：给后续所有校验提供可 join 的对端轴，替代本仓当前 0 命中的 D 编号词表。
- 交付物：`WF/layout/soul_capability_reference.v1.json`（108 原子能力 + 13 价值流（9 BVS + 4 CVS）+ 53 席与首链 3 席 9 槽 + 冷启动 required `[5,5,6]` + 18 条脱敏规则），逐行带 soul 源路径锚点与 sha256；`WF/scripts/sync_soul_capability_reference.py`（`--check` 防 drift，只做 mirror 与断言）。
- 落点：`WF/layout/`、`WF/scripts/`。
- 验收：断言 `capability_id` 恰 108（域分布 11/9/12/13/12/11/10/11/10/9）、`value_stream` 恰 13、席位 3 + 槽位 9 集合与 soul `seat-bindings.v1.json` 精确相等；**本仓不得出现任何改写 108/116/53 分母的行**。
- 对齐：**接住 HR-49（缺失）、HR-03（部分）**；C1/T4 编号隔离落地。

**WP-06 连接键台账 `capability_supply_map.csv`（L2，本方案唯一连接件）** `W1 建账 · W2 才谈进目录`
- 目标：把四个连接键从 0 命中变成「100% 有值或显式缺口」，并作为四本账分立的唯一落点。
- 交付物：`WF/layout/capability_supply_map.csv`（270 行骨架 = 259 skill + 8 workflow 分型文档 + 3 tool_service，四轴列见 §4.2）；`WF/layout/scripts/sync_capability_supply_map.py`（`--check`，never-infers；输入 = registry + catalog + `presets/experts/*.md` 反查 + `presets/workflows.json`）；`WF/layout/scripts/tests/test_capability_supply_map.py`（闭表/正则/负例）；无条件接入 gate 与 CI；`WF/src/backend/app/adapters/{amazon,reddit,youtube}.py` 首次登记为 `tool_service` 行。
- 落点：`WF/layout/`、`WF/layout/scripts/`。
- 验收：行数 == 270 且每行 `slug` 匹配 `^[A-Za-z0-9][A-Za-z0-9._-]{0,127}$`；`asset_kind` ∈ 六闭表；`capability_id` 命中 108 值集（0 自由文本）或同时具备非空 `explicit_gap_reason`；`seat_ids` 全匹配 soul 正则，出现 `specialist-seat-NN` 即 FAIL；`permission_tier` 恒 `read_only`；`store_registry_state` 首批全为 `not_registered`；改一个值后 gate FAIL；无第二份含 `seat_id` 的机器件（grep 断言）。
- 对齐：**接住 HR-01、HR-04、HR-05、HR-06、HR-09、HR-12、HR-29、HR-33、HR-40、HR-47、HR-55①②③**。

**WP-07 卖家面脱敏方向反转纠正（最高危先行）** `W1 · 剥离是收紧可见性，不受「不得点亮」限制`
- 目标：解除本仓「主动暴露治理 ID」与 soul 物理剥离要求相反的最高危冲突。
- 交付物：`WF/layout/soul_seller_sanitization_rules.v1.json`（从 pinned mirror 派生）；`WF/skills/_shared/seller_sanitizer.py` + `test_seller_sanitizer.py`（以 `(rule_id, pattern, ignorecase)` 三元组序列为唯一基准，正反例直接复用 soul 规则集内样本）；剥离点接进 `WF/skills/_shared/market_compiler.py`、`WF/src/backend/app/api/market.py`（`skills.json` / `SKILL.md` / `bundle.zip` 三条出口）与 `/market` 前端投影；本仓 5 条 `FORBIDDEN_HOST_PATTERNS` 保留为宿主品牌补充集并在映射件标注与 18 条的关系；CI 断言三元组序列与契约逐条全等；`wf-a-market..wf-h-enable` 加 `internal_only` 并禁止出现在 feed。
- 落点：`WF/skills/_shared/`、`WF/layout/`、`WF/src/backend/app/api/`。
- 验收：对 259 条 catalog 全量跑剥离后治理 ID 与禁词命中数 == 0（`AGT-数字`/`MGT-数字`/`D01..D10`/`BVS-`/`CVS-`/`K0..K8`/`DUTY-`/`SKILL-AGT-`/`specialist-seat-`/真实 ASIN）；把本地规则改一个 flag 后 gate FAIL；纠偏记录含「小写 `d-traffic` 不命中 `RULE-DOMAIN-CODE`」；剥离前后展示差异清单落 `tmp/outputs/` 供人工确认前端受损面。
- 对齐：**接住 HR-32（冲突）、HR-55⑤**；C6 裁决落地。

**WP-08 供给态三态分立 + 8 条 workflow 条目摘出 + 版本区间与缓存修复** `W1 · 把已误亮的摘下来`
- 目标：消除「单布尔充当供给态」与 Wave 1 期间的「点亮」违例，并修掉既有发布断点。
- 交付物：`market_compiler.py`/`scripts/compile_sanbao_market.py` 输出新增 `declared_supply_state`/`runtime_gate_state`/`store_registry_state` 三字段；8 条 `kind=workflow` 在对外可见集置 `not_registered` + `preparing`（本地台账行保留）；`min_sanbao_version` 由 1.0.0 改为与现网 0.2.6 兼容的区间口径（`sage_host_semver_range` 语义）；`WF/src/backend/app/api/market.py` 的 `_load_compiled_catalog` `lru_cache(maxsize=1)` 改为按 `catalog_sha256` 失效；`trust=verified`/`eval_badge` 措辞降级；生产 251 vs 本地 259 的差异作为 `runtime_gate_state=false` 证据写入 `WF/docs/reviews/sanbao-real-device-delivery-20261214.md` 回写段。
- 落点：`WF/skills/_shared/`、`WF/scripts/`、`WF/src/backend/app/api/`、`WF/src/backend/app/data/`。
- 验收：对外 feed 中 `kind=workflow` 且 `installable=true` 的条目数 == 0；客户端 0.2.6 可解析版本过滤且 259 条不再整体判不兼容（给过滤前后计数）；rsync 新 catalog 后不重启即生效（或明确记录仍需重启并据此置 `pending`）；`declared ≠ runtime` 的行必须有证据引用。
- 对齐：**接住 HR-18（冲突）、HR-43（冲突）、HR-13（缺失，本仓侧可做的字段部分）、HR-30（缺失，字段部分）**。

**WP-09 工作流单一真源裁决与两类分型（核心结构性动作）** `W1 建模 · W2 才谈可执行`
- 目标：把四套互不校验的表示收敛为「一源三投影」，并显式承认 workflow 类本周期不可供给。
- 交付物：`WF/presets/workflows.json` 升 `preset-workflows.v2`（补 `stages[]` 全语义，见 §4.2 L3）；`WF/src/backend/app/services/routing.py:11` 的 4 条硬编码退役为生成投影；`WF/layout/graph-testing/graph-route-map.csv` 降为投影；registry 新增 `workflow_class`（`document` 永久 `summary_only`+`executable=false` / `executable` 受 S5+handoff 门）；新脚本 `WF/layout/scripts/validate_workflow_single_source.py`（交叉校验四套同源 + 成员技能名是否仍在 259 catalog 内，进 gate）；`WF/scripts/build_workflow_skills.py` 改为消费 stage 语义（替换 `n_members//5` 机械分块）；`WF/docs/adr/ADR-0027-workflow-single-source-and-asset-typing.md`（记录真源选择与分型规则；**不擅自推翻 ADR-0026**，升 runnable 需先立推翻它的 ADR）。
- 落点：`WF/presets/`、`WF/scripts/`、`WF/src/backend/app/services/`、`WF/layout/`、`WF/docs/adr/`。
- 验收：`validate_workflow_single_source.py` 退出 0；8 条 `wf-*` 每条 `stages ≥1` 且每 stage 同时具备 `targetSkills`/`enterConditions`/`handoffConditions`（`steps` 键不再 ABSENT，逐条断言）；成员技能缺失清单可机读输出；对外声明里 `workflow_class=document` 的行一律 `store_registry_state=not_registered`；映射件对 workflow 类整类记 `Declaration.status=not_applicable` + 结构化理由。
- 对齐：**接住 HR-16（缺失）、HR-17（部分）、类型覆盖 A（冲突）**。

**WP-10 运行态契约化：状态映射表 + unknown + 幂等 + 运行三件 + 事项边界** `W1→W2 边界（内部执行面可先做，对端接入等 Wave 2 沙盒）`
- 目标：让本仓的运行/回执语义可被契约断言，且不再把未知改判。
- 交付物：四张「原状态 → 契约态」映射表（run / job / gate-run / 计划）落映射件 + 常量导出，ORM choices 与之对账；`skill_runner.py` 废除 `job.status='skipped'` 充当未知改判，新增 `unknown` 与 `operation-reconcile-required` 通道；`WF/src/backend/app/api/workspaces.py` 的 `POST /runs/{run_id}/execute` 增 `Idempotency-Key`（同键不重跑、冲突 409）与受控取消端点；`run.id` 加与 soul `R[0-9A-Z]{9}` 的兼容映射；`skill_runner.execute_chain`（现把上步输出以 `_previous_skill`/`_previous_output` 合并进同一 dict）改 typed handoff（JSON Schema 子集，未知关键字与远程 `$ref` fail-closed）；停跑双事实（`run_stop_state` / `quota_settlement_state`）按本仓无 Credits 概念如实声明 `not_applicable`；映射件显式声明「本仓不承担 Receipt 上报（桌面宿主职责）与事项绑定三则（Sage/Store 职责）」。
- 落点：`WF/src/backend/app/services/`、`WF/src/backend/app/api/`、`WF/src/backend/app/models/`、映射件目录。
- 验收：run/job/gate 三套枚举各有映射行且无未覆盖取值（单测穷举）；映射表把 `completed`/`accepted` 判为经营达标即测试失败（CON-06 红线断言）；人为制造 60s 超时后终态为 `unknown` 而非 `skipped`；重复同一幂等键不产生第二次执行（断言事件数不变）；上步输出不符下步 input schema 时在派发前被拒并落 `policy_verdict`。
- 对齐：**接住 HR-11（冲突）、HR-14（缺失）、HR-15（缺失）、HR-13（缺失）、HR-12（缺失，partial_blocked 派生规则）、HR-51（缺失，声明部分）**；C2 裁决落地。

**WP-11 准入运行落库留痕 + 迁移纪律 + 冻结三元组** `W1`
- 目标：把「14/15 表 0 行」变成「至少一条可反查的真实准入链」。
- 交付物：一次真实六道门禁准入运行落库（`skill_submissions`/`skill_revisions`/`skill_gate_runs`/`skill_rule_ledgers`/`skill_routing_cases`/`workflow_runs`/`jobs`）；原子规则迁移账本落地（`rule_id/source/rule/destination/status/evidence`，`UNRESOLVED` 与无理由 `DROPPED` 判失败，`REWRITTEN` 不得降约束强度）；新建 `WF/src/backend/migrations/`（alembic，Expand-Only 纪律，对应契约列车第③步缺口）；gate 产物元数据写入被测冻结三元组；台账分域声明（本仓台账仅供给侧技术台账，不镜像企业 `CompetencyEvidence`，不写 0002 云端表）。
- 落点：`WF/src/backend/app/services/refinery_service.py`、`WF/src/backend/app/models/`、`WF/src/backend/migrations/`、`WF/data/`。
- 验收：`sqlite3` 查询上述 7 表行数全部 ≥1；每条 gate run 可反查 `revision.bundle_sha256` 且一致；把 `skill_rule_ledgers` 清零后新增断言必须 FAIL；手改生成物或绕过 gate 的负例被拒；持久 DB 归属与脱敏规则书面确定（避免把候选品牌词写进留痕）。
- 对齐：**接住 HR-37（缺失）、HR-41（缺失，实测登记部分）、HR-44（缺失，本仓可做的登记字段部分）、HR-34（部分）**。

**WP-12 确定性核算器与弃权机读化** `W1 先做 1 件打通契约形状（决策点 8）· W2 补齐四件`
- 目标：解锁 skill 类五门中的「确定性核算绑定」与「缺依据弃权」两门。
- 交付物：`WF/skills/_shared/deterministic_calc.py`（`calc-margin-roas` / `calc-dim-freight` / `calc-listing-compliance` / `calc-1688-tiered`，形状取自 soul `sage-deterministic-calculators-v1.schema.json` 的 `$defs`）+ `test_deterministic_calc.py`（100% 覆盖含负例）：`Decimal` 精确（DecimalString ≤6 位小数或最小货币整数，禁 JSON 二进制浮点）、`formula_version` 版本戳、`llm_freehand_arithmetic_allowed` 恒 false、verdict 三态 `PASS|FAIL|INDETERMINATE_MISSING_INPUT`、缺输入时 `missing_fields` 非空且 `outputs=null`、低样本 `SAMPLE_INSUFFICIENT`；把 verdict 结构写进 74 条 typed I/O schema 与 `s5_contract_harness` 断言；四类计算命中扫描脚本（列出正文声称触及四类计算但未绑定核算器的 skill → 全部置 `explicit_gap` 且不得进候选草稿）；`WF/skills/_shared/ecom_kpi.py` 的 pandas 浮点路径与核算器边界声明（不混用）；`WF/skills/amazon-prelaunch-ad-budget/`、`amazon-prelaunch-margin-check` 的散文口径改为调用核算器。
- 落点：`WF/skills/_shared/`、`WF/skills/amazon-prelaunch-*/`。
- 验收：`CalculatorInvocation` 12 必填全构造通过；置 `llm_freehand_arithmetic_allowed=true` 即校验失败；输出 JSON 不含二进制浮点字面量（测试断言）；四态负例全绿；扫描脚本输出的未绑定清单 == 台账中该批 `explicit_gap` 行数。
- 对齐：**接住 HR-23（缺失）、HR-24（部分）、HR-25（部分）**。

**WP-13 严格投影 schema + canonicalJson + 双端 consumer test** `W2（schema 与夹具可在 W1 落）`
- 目标：让本仓产物可被 soul/Store 离线校验，且三类断言真有牙齿。
- 交付物：`WF/src/backend/app/schemas/supply.py`（`PlanItem`/`CatalogRecord`/`AccessReceipt` 投影模型，Pydantic `extra="forbid"` 等价 `additionalProperties:false`，六类 `asset_kind` 与五桶常量、分项四态常量；**仅作离线校验模型，本包不注册 HTTP 路由**）；`WF/skills/_shared/canonical_json.py` + 单测（与桌面端字节级一致，以 soul 黄金夹具向量逐项固化）；`WF/layout/scripts/tests/test_soul_contract_consumer.py` 三类断言（枚举精确相等 / 摘要可复算 / 资产真实可运行）；`WF/tests/fixtures/soul-golden/` 复现 soul 负例（`unexpected-item-field`、非规范化 payload、`gap-*` 接口值、`specialist-seat-NN` 作主键、`staged` 态、必选未全绿但 `retain_safe_components=true`、跨市场规则外推、真实 ASIN 与内部 ID 泄漏）；契约目录缺失时显式 skip 并打印原因。
- 落点：`WF/src/backend/app/schemas/`、`WF/skills/_shared/`、`WF/layout/scripts/tests/`、`WF/tests/fixtures/`（不新增 `app/api/supply.py`，也不改 `app/main.py` 路由注册）。
- 验收：投影输出逐条通过 soul `sage-access-plan-v1` / `sage-store-registration-access-v1` 离线校验（无远程 ref）；给 `PlanItem` 多发一个 `name_zh` 必须被拒；`payload_sha256` 重算相等；黄金夹具每个 `expect:fail` 变异均被拦截且报 case id；冷启动 required 计数断言 == `[5,5,6]`；两处 `seat_id_pattern` 相等。
- 对齐：**接住 HR-10（缺失）、HR-33（缺失）、HR-53（缺失）**；`CatalogRecord` 16 必填的来源二选一在此包给出结论（扩 manifest vs registry 承担登记真源），并回写 WP-06 列定义。

**WP-14 Frontmatter 双规范映射件 + 本仓枚举自等先修** `W1 映射层 · W2 才议 schema 升版`
- 交付物：映射件 `skill-frontmatter-mapping`（`applicable_scopes ← business_scenarios/scenario_key`；`required_knowledge_tiers`/`required_calculators`/`permission_ceiling` 作待补必填并写明生成规则）；修三处枚举自等（`WF/docs/universal-skill-schema.md:115/323` 去掉 `allowed`、`WF/skills/_shared/s5_contract_harness.py` 期望集、投影常量集三方对齐）+ 枚举一致性单测；台账补四列并由 WP-06 生成器填充。
- 验收：全仓 `grep` 后 `network_access` 权威定义只剩一处且不含 `allowed`；259 条在映射层均有 `permission_ceiling=read_only`（无声明即 `explicit_gap`）；一致性单测绿；不改 259 份正文（映射层路线）。
- 对齐：**接住 HR-21（冲突）、HR-06（缺失）**；C5 裁决落地。

**WP-15 触发证据处置（二选一，需决策点 3 拍板）** `W1`
- 交付物：路径 A = `WF/eval/routing-bench-parts/part-workflows.json`（8 条每条 ≥3 正例 + ≥2 hard-negative 真实口吻用例，禁止照抄 description）+ 重跑 `WF/eval/routing-bench.json` 使 `n_skills` 与 catalog 对齐；路径 B = 显式声明「不可路由资产」并改 `WF/scripts/build_routing_bench.py` 机读排除出分母（排除清单在 gate 报告可见）。
- 验收：A 则 `route_bench --tier lexical --diff` 无 REGRESS 且 hit@1 ≥ 基线（若回归必须记录并回退，不许沉默）；B 则 `workflow-*` 出现在排除清单且 `n_skills` == 259 − 排除数；两条路径都要求 `n_skills` 与 catalog 一致。
- 对齐：**接住类型覆盖 A/C 的触发证据面**，并消除「0 用例充当通过」。

**WP-16 六动作退出矩阵最小实现 + 共享依赖锁 + 签认载体** `W2（W3 前完成）`
- 目标：把「退役 = 移目录 + 改 status」拆成契约要求的六个独立动作，并落 D-77 载体。
- 交付物：`disable_capability / unbind_assignment / revoke_authorization / uninstall_local_package / release_entitlement / archive_or_purge_data` 六个分立入口与分立留痕行（`WF/src/backend/app/api/lifecycle.py` + 台账表），**正确口径**：六动作属灵魂仓标准 **§3.6（D-65 / D08 六动作不可合一退出矩阵 + `#WO-*` 跨工单共享依赖保护锁）**，而 `D08-08` 是单个 P0 原子能力「外部结果未知态按经营影响受控中断 + 停止与释资源分核」（IMPL-PART）——两者**不得合写**，本仓在映射件里分列两栏；`#WO-*` 等价引用计数锁（退役/删除前扫 6 类指针：`WF/assets/registry.yaml`、`WF/src/backend/app/data/org_taxonomy.json` + `WF/scripts/taxonomy_mappings.json`、Sanbao `scripts/81-mapping.json` 别名、`WF/xpert/` 归位、`WF/presets/` 四件、`WF/layout/` 生成物）；`WF/layout/acceptance_ledger.csv`（8 字段）+ `WF/scripts/record_acceptance.py`（从 gate 产物自动填 `subject_sha256`/`evidence_refs`，禁手填；`producer == verifier` 即 FAIL）；`WF/docs/workflows/skill-lifecycle-workflow.md` **原位更新**（加 M0-M4 对照与六动作段，保持唯一权威流程地位，不新建平行文档）。
- 落点：`WF/src/backend/app/api/lifecycle.py`、`WF/layout/`、`WF/scripts/`、`WF/docs/workflows/`。
- 验收：六动作分别有独立入口与独立留痕行（不得合成单一按钮或布尔）；对被 `presets/assembly-index.json` 引用的 skill 执行 `uninstall_local_package` 必须硬拒并提示先 `unbind_assignment`；未归图节点（184 条 `CATALOG_UNASSIGNED`）**只允许 unbind、禁止 uninstall**；purge 负例证明不级联删除已签认产物与共享账本；acceptance_ledger 每行 8 字段非空且 role 互异。
- 对齐：**接住 HR-31（缺失）、HR-42（缺失）、HR-41（缺失，第 6 联）**；C9 裁决落地。

**WP-17 binding 候选草稿 + 候选台账 + 首批 supporting 提交集** `W1 产草稿 · 点亮需 soul entries + ORV`
- 交付物：`WF/scripts/build_soul_binding_candidates.py`（从台账产出可直接并入 soul `capability-binding.v1.json` 的 11 字段 entries 草稿；校验 `seat_id` 正则、`duty_slot_ids ⊆ seat-bindings` 集合、`asset_kind` ∈ 六闭表；**只产草稿、不写对端**——四步锁步第①步属灵魂仓立宪权）；`WF/under_review_skill/` 标为 M0 隔离池等价物并强制「筹备声明 · 不可启用」注记，构成 CapabilityCandidate 候选台账；首批提交集锁定为 **41 个 `network_access=denied` 且 executable+typed 的入口 + 3 个只读适配器 + VOC 四家族**，一律 `first_chain_use=supporting` 并披露「非 Store 工作流、属方法与可执行脚本层」；逐能力映射草稿件（108 行 candidate/supporting/context/none + 路径 + SHA）；产物落 `WF/tmp/outputs/` 或 `WF/drafts/analysis/`，不进正式区。
- 验收：草稿每条 11 字段齐备；`first_chain_use` 全表 == `supporting`（必需集不得扩张）；草稿不含本仓 `wf-*` 与 4 条 routing 模板作为 runnable workflow；`asset_version` 来自真实发布钉版（不得统一写 1.3.0 而来源未披露）；对端未落地前 `store_registry_state` 一律 `not_registered`。
- 对齐：**接住 HR-02（缺失）、HR-46（缺失）、HR-47（部分）、HR-49（缺失）、HR-48（冲突）**。

**WP-18 三个只读适配器身份化 + 逐工具契约 + 凭据句柄化** `W2`
- 交付物：`amazon/reddit/youtube` 三个适配器登记为 `tool_service`（`asset_kind` 六闭表内、`engine_interface_version` 走 `svc-collector-v1` 或 `mcp-v1`、`permission_tier=read_only`）；版本化工具目录 + 逐工具 I/O 与动作权限 Schema + 错误查询契约 + 超时与权威对账入口；契约中**显式声明「无外部写副作用」**（而非默认）；`WF/src/backend/app/core/config.py` 凭据改为句柄式存取，审计 `WF/src/backend/app/adapters/*.py` 与 uploads 路径是否把凭据写入日志/落库（本轮未逐行核验，列为待查）；深跳转零凭据（只传脱敏 `matter_ref`/一次性票据）与受控 HTTPS 白名单校验器。
- 验收：三行在台账中 `asset_kind=tool_service` 且 `entrypoint` 可解析；逐工具 schema 通过 `json_schema_validator`；断言 `readOnlyHint` 不替代服务端校验的负例存在；凭据审计结论落文档（含「未发现」也要有扫描证据）；soul 拦停项「adapters 默认 mock，MOCK 不得作经营证据」在契约里以 `limitations` 披露。
- 对齐：**接住 HR-27（缺失）、HR-20（缺失）、类型覆盖 F（缺失）**。

**WP-19 三类资产整类 `not_applicable` 结构化申报 + 账务边界** `W1`
- 目标：用「结构化理由」关闭本周期无法胜任的三条线，而不是为凑六类造实物。
- 交付物：映射件对 `workbench`(E90)/`knowledge_base`(E92)/`extension_package`(E93) 三类整类记 `Declaration.status=not_applicable` + 理由（内部精炼台 ≠ 卖家工作台；知识以 `skills/*/references/` 明文存在、无 `.sagepack`/Ed25519/`half_life`；无宿主扩展形态）；`references/` 并入 skill bundle 的约束核对（≤16 文件 / ≤262,144 字符 / SKILL.md ≤60,000 UTF-16 码元）；账务面（`X-Billing-Account`/400/403/429）记 `not_applicable` 并承诺 Wave 3 前不自实现平行账务；`core_skills_library/` 的可路由性声明（本仓定位为不可路由资料库）；合规/税率类 skill 在补 K 级与时效前一律 `explicit_gap`（禁进 AccessPlan）。
- 验收：三类 `not_applicable` 均有结构化理由且引用 soul 条款；bundle 不变量在编译期断言；`grep` 确认本仓无自造账务实体；合规类 skill 的 gap 行数与扫描清单一致。
- 对齐：**接住 HR-19、HR-26、HR-28、HR-29、HR-30（全为缺失）+ 类型覆盖 B/D/E（缺失）**。

**WP-20 12 项业务参数显式化与「缺失即阻塞」** `W2`
- 交付物：本仓真正依赖的参数显式建模（各渠道幂等键与对账周期、冷启动达标样本量含「有效评论 ≤29 条 0 Credit 免扣」阈值、记忆颗粒度与留存期）；`WF/src/backend/app/core/config.py` 由「缺参数走默认值」改为「缺失即阻塞依赖该参数的操作，但不阻塞无关只读/静态工作」；`WF/docs/contracts/`（或 `docs/api/`，见 §5.3）里逐项标注「本仓不使用/待对端注入」。
- 验收：12 项在台账各有「已建模 / 不适用+理由 / 缺失即阻塞」三态之一；负例：缺幂等键周期时依赖它的操作被拒而非走默认值。
- 对齐：**接住 HR-50（部分）**。

### 5.2 缺失/冲突项覆盖核对表（第 2 节全量，无遗漏）

| 项（状态） | 接住的 WP | 项（状态） | 接住的 WP |
|---|---|---|---|
| HR-02 缺失 | WP-17 | HR-27 缺失 | WP-18 |
| HR-04 缺失 | WP-06 | HR-28 缺失 | WP-19（不申报）+ 风险 R-05 |
| HR-05 缺失 | WP-05 / WP-06 | HR-29 缺失 | WP-06 / WP-14 / WP-19（部分→R-05） |
| HR-06 缺失 | WP-06 / WP-14 | HR-30 缺失 | WP-19 + WP-08（区间口径） |
| HR-10 缺失 | WP-13（仅输入件） | HR-31 缺失 | WP-16 |
| HR-11 冲突 | WP-10 | HR-32 冲突 | WP-07 |
| HR-12 缺失 | WP-06 / WP-10 | HR-33 缺失 | WP-13（来源二选一待拍板） |
| HR-13 缺失 | WP-08（字段）+ WP-10（声明） | HR-37 缺失 | WP-11 |
| HR-14 缺失 | WP-10 | HR-39 冲突 | WP-03 / WP-06（四本账列） |
| HR-15 缺失 | WP-10 | HR-41 缺失 | WP-11 / WP-16 |
| HR-16 缺失 | WP-09 | HR-42 缺失 | WP-16（载体，达成需真人→R-03） |
| HR-17 部分 | WP-09 / WP-15 | HR-43 冲突 | WP-08 |
| HR-18 冲突 | WP-08 | HR-44 缺失 | WP-11（登记字段）+ 风险 R-07（依赖对端构建） |
| HR-19 缺失 | WP-19 | HR-45 冲突 | WP-03 |
| HR-20 缺失 | WP-18 | HR-46 缺失 | WP-17（不可主张必需位） |
| HR-21 冲突 | WP-14 | HR-48 冲突 | WP-03 / WP-17 |
| HR-23 缺失 | WP-12 | HR-49 缺失 | WP-05 / WP-17 |
| HR-24 部分 | WP-12 | HR-51 缺失 | WP-10（不承担声明） |
| HR-25 部分 | WP-12 / WP-13 | HR-53 缺失 | WP-02 + WP-13 |
| HR-26 缺失 | WP-19（不承担） | HR-54 冲突 | WP-03 |
| HR-29 见上 | — | HR-56 冲突 | WP-01 |
| 类型覆盖 A 冲突 | WP-09 | 类型覆盖 B/D/E 缺失 | WP-19 |
| 类型覆盖 F 缺失 | WP-18 | 类型覆盖 C 部分 | WP-06 / WP-12 / WP-14 |

`[事实]` 接不住而必须显式进风险的 5 项：**HR-28**（`.sagepack` + Ed25519 无实物、对端无远程通道，本周期整类不申报）、**HR-44**（D-76 冻结基线依赖 soul/Store 测试构建与 4 角色夹具，本仓只能登记字段）、**HR-42**（三权分离需具名真人，本仓只能落载体）、**HR-20 的凭据审计**（本轮未逐行核验 adapters 落日志/落库）、**HR-10/HR-13/HR-26**（签发与回执上报属 Store/桌面宿主职责，本仓只做输入件与 `not_applicable` 声明）。

### 5.3 映射件落点与命名（本仓目录纪律，需决策点 4 拍板）

三份原方案对「适配映射件」的落点给法不一（两案写 `WF/docs/contracts/`，一案写 `WF/docs/api/`）。本方案的裁决：

- 本仓**无契约立法权**，`docs/contracts/` 这个名字在本仓语境里会被读成「本仓有一份契约正文」，与 soul「不得伪造第二套注册表/平行规范正文」相冲。
- 但 `docs/repo-layout.md` 的顶层矩阵现无该目录，且 soul 侧 consumer 件（`contracts-pin.json`）落的是仓根。**建议**：映射与规范件一律落 `WF/docs/api/`（`docs/api/` 是 soul 六类标准正文所在的对等语义层，本仓该目录当前不存在，需在 `WF/docs/repo-layout.md` L21-26 顶层矩阵补一行定位），`WF/docs/contracts/` 不新建；`docs/reviews/` 只放证据态投影与对账台账类；草稿一律带 `-draft-YYYYMMDD` 且不入正式区。
- `[事实]` 与本仓纪律冲突需澄清的一点：本方案要求映射件带 `-stable` 的说法（原方案沿用）在 soul 未裁决前不成立，**本方案统一改为 `-draft-20261220` 落 `drafts/analysis/`，转正由 WP-01 的裁决驱动**。
- 命名沿用本仓既有风格（`lute-*` / `sanbao-*` 前缀 + 用途 + 状态），不引入新顶层目录。

## 6. 高质量能力治理模型

> 核心定义：**「高质量」= 每条能力都能被一个不认识作者的独立验收人复验**。本仓的问题不是缺门禁（gate 24 项 + 六道准入 + S5 强契约都是真的），而是**门禁结论不可归因、不可独立复验**。所以治理模型的第一原则是先让结论可复验，再让资产变多。

### 6.1 分级验收：不是所有资产都走六类标准全验收

`[事实]` soul 侧对本仓的定位是「设计态参考与候选供给，非能力基线、非产品仓、非契约对象」，且 114 仓外源池的接入 SOP 是七步（快照→三查→贡献边复核→资产映射→净室抽取→准入演练→复盘冻结）。本仓按**风险 × 对外承诺**分三级，避免把 259 条一律推上全验收（那会把治理成本转嫁给 soul/CIG）：

| 级别 | 适用对象（实测规模） | 验收内容 | 不得声称 |
|---|---|---|---|
| **G1 全验收**（六类标准检查单完整走） | 首批对外提交集：**41 个 `network_access=denied` 的 executable+typed 入口** + **3 个只读适配器** + **VOC 四家族**（约 48 条，占 259 的 18%） | 六组交付材料 + 六联单 + 五类一票否决 100% + 四类合成夹具 + consumer test 三类断言 + 四方签认载体 | 不声称必需位、不声称 M3/M4、不声称经营达标 |
| **G2 轻量候选通道** | 其余 **31 个含外联副作用** + **33 个 `approval_required=true` 但无权限模型** + 已 typed 但未进首批者 | 只做登记 + 净室 + 缺口声明（`explicit_gap`），不进 AccessPlan、不进必需集、不主张可挂载 | 不产 binding 草稿；不得出现在对外可见集 |
| **G3 候选台账（M0 隔离池）** | **185 条 `network_access=unknown` / `risk=unclassified` 的纯文档 skill**（其中仅 23 条带 eval 报告可作 M2 起点）+ `under_review_skill/` 全部 | 一行台账 + 「筹备声明 · 不可启用」注记 + 归属缺失理由 | 严禁上架、严禁绑职责槽（E1/E0 候选不得提前占位） |

`[事实]` 取消统一百分比门槛：本仓现存 `quality_doctor` 六维 ≥85 pass / ≥70 fail 与 `docs/workflows/skill-lifecycle-workflow.md` 晋升 ≥85，直接撞 soul「不设六类统一百分比、禁止把 D-60 的 ≥80% 外推」。**处置**：85/70 保留为**本仓内部内容质量线**（不对外声称为专业交付判据），对外另立**逐能力专业交付判据**（E96：开发前提出、正式验收前冻结版本、由能力制作方提出 + 专业域责任方确认）。

### 6.2 生命周期：候选 → 绑定 → 执行 → 证据 → 复验 → 退役

```
candidate(M0) ──净室三查──▶ cleansroom(M1) ──合成夹具+五门──▶ fixture-verified(M2) ──[ORV 评审]──▶ offered ──▶ retired
  under_review_skill/        BOS/SRC-009/015/179 0 命中         4 类夹具 + 逐能力判据              soul 侧签发      六动作分立
  + 台账行 not_registered    + SPDX/许可 + 18 规则 0 命中         + 三权分离评审件 + bundle_sha256   本仓无权跨越     不是移目录
      │                          │                                  │                                  │              │
      └ 证据态不因来源数上调      └ 未过即 preparing                  └ 上限锁 M2，禁宣称企业生产验证      └ 需宿主签认门  └ #WO-* 引用计数锁
```

- 每态的进入门槛与退出动作都必须**机读**（写进 `capability_supply_map.csv` 的 `declared_supply_state` + `signoff_state`），gate 断言：`declared_supply_state=available` 的行若 `signoff_state` 为空即 FAIL。
- `[事实]` **`candidate → offered` 之间有一道本仓无法自开的门**：D-74 ⑤「六类接入的宿主签认门在桌面 AccessPlan 实现（垂直切片 2）前保持未闭合」。所以本仓生命周期的最高可达态在当期是 `fixture-verified(M2) + 草稿已投递`。
- **退役口径（必须写对）**：六个退出动作 `disable_capability / unbind_assignment / revoke_authorization / uninstall_local_package / release_entitlement / archive_or_purge_data` 属灵魂仓标准 **§3.6（D-65 / D08 六动作不可合一退出矩阵与 `#WO-*` 跨工单共享依赖保护锁）**，必须分别可触发、分别确认、分别留痕，禁做单一黑盒按钮，严禁级联删除 BusinessMatter 事件账本/已签认产物/共享知识库；而 **`D08-08` 是单个 P0 原子能力**（外部结果未知态按经营影响受控中断 + 停跑与释额**双事实通道**，六联单第 4 联把二者并列列出）——**两者不得合写为「D08-08 六动作」**。
- 本仓 184 条 `CATALOG_UNASSIGNED` 未归图部分**只允许 `unbind_assignment`、禁止 `uninstall_local_package`**（引用计数锁的前置是归属完成）。

### 6.3 证据格式（对外唯一可引用形态）

`[推断]` 一条证据必须同时满足「可寻址 + 可复算 + 可归因」，否则按 soul 红线判无效：

```json
{"kind": "gate_run|s5_contract|route_bench|eval_report|acceptance",
 "subject": {"slug": "...", "pinned_version": "...", "subject_sha256": "<64 hex>"},
 "frozen_basis": {"sage_commit": "d8b04e2", "store_commit": "abc5ce6", "wf_catalog_sha256": "ce581174…"},
 "path": "WF/…", "revision": "…", "produced_at": "…",
 "verdict": "PASS|FAIL|INDETERMINATE_MISSING_INPUT|SAMPLE_INSUFFICIENT",
 "account": "tech_access|professional|published|business_outcome",
 "signoff": {"role": "verifier", "signer": "<真人>", "conflict_declaration": "…"}}
```

- 四类**不得**充当证据：概念卡、LLM 标签/自评高分、卡片数量、UI 截图、Mock 输出、口头确认（soul 证据红线；本仓 soul 拦停项另记「adapters 默认 mock，MOCK 不得作经营证据」）。
- 三条写进 gate 的红线：**(a)** 静态代理不得冒充行为证明（本仓 `assess_s5` 只遍历 4 个 pilot、enforcer 靠源码 token grep，必须改为附负向执行测试，现有 4 家族 11 条 SkillRunner 负向测试是最低样板）；**(b)** `skipped`/超时不得改判未知态，必须 `unknown` + `operation-reconcile-required`；**(c)** 陈旧即不通过——沿用 `get_six_gate_summary` 的「gate run 必须与 `revision.bundle_sha256` 相同否则记 missing」语义，扩展到 supply_map、sanitizer 规则序列、route-bench `n_skills`、docs 能级数字四处。
- 汇报必须三级分开：Schema/夹具对账通过 / consumer test 通过 / 真实生产接入通过；`planned`/`not_registered` 不得展示为可用；四本账任一通过不推导其余，未知不补成功。

### 6.4 不同工作流（13 价值流 × DEV-10）的差异化验收

`[推断]` 供给侧最容易犯的错是「哪条能力像我们就供给哪条」。每条本仓资产在台账里必须挂 1 个 `value_stream` + 1 个 `dev10_package`，并按流给不同门槛：

| 流族 | 本仓对应存量 | 该流的差异化门槛 | 本仓当期可承诺上限 |
|---|---|---|---|
| BVS-01 / BVS-03（GMV、补货采购） | 定价/促销/库存/运费类 skill | **确定性核算绑定 + 缺依据弃权**（命中四类计算） | 核算器建成前一律 `explicit_gap` |
| BVS-02（新品需求到商业验证） | 市场情报/竞品/需求验证类 | 代表任务 + 反例 + `SAMPLE_INSUFFICIENT`（有效评论 ≤29 条须为可注入参数，缺失即阻塞） | supporting，禁占必需位 |
| BVS-04 / BVS-07（合规上架、质量事件） | `ecommerce-gdpr-compliance` 等合规类 | **K0-K8 来源等级 + 半衰期 + 跨市场外推阻断**（本仓 K 级标注 0 处，是可直接判负的安全面） | 不补 K 级则不供给 |
| BVS-05 / 08 / 09（服务留存、复盘、品牌） | VOC 四家族 + 内容/品牌类 | 结果复核语义：报告交付 ≠ 经营结果复核（D-57）、工单完成 ≠ 事项达标（CON-06） | 只交方法与产物，不交达标结论 |
| BVS-06 / CVS-03（数据产品、Tool/MCP 交付） | 3 个适配器 | 逐工具 I/O + 动作权限 Schema + 幂等 + 权威对账 + 显式声明无写副作用 | tool_service 候选（read_only） |
| CVS-02（知识与 Skill 供应） | `skills/` 259 + `core_skills_library/` | M0→M2 净室阶梯 + 引用建卡无断链（184 条未归图 + `pending_supply` 224 待建位是断链面） | **本仓最强面**，也是唯一可主张的方法供给 |
| CVS-01 / CVS-04（岗位场景产品化、Release 保障） | 无对应实物 | RoleReleaseBundle / 五类契约候选 | 不申报，记 `not_applicable` |
| DEV-10 P-06（外部开发者与供给方生态） | — | 排第三波且 E27 门槛另行裁定 | 首批只能官方自建，方案不得假设外部接入通道存在 |

### 6.5 失效与降级规则

| 触发 | 动作 | 依据 |
|---|---|---|
| 来源 sha256 变更未重打快照 | `stale → missing → 不通过`（不得追认） | 本仓既有 digest 纪律 + soul「漂移即 FAIL」 |
| 知识/合规切片到达半衰期或法规失效日 | 自动降级 `stale_requires_reverification`，并阻断其作为高风险合规/税率放行的唯一依据 | soul §2.4（本仓当前 0 实现，属缺口） |
| 契约升主版本（删必填、收紧枚举、改 canonicalJson 算法、提 `eventSchemaVersion`、改席位主键格式） | 本仓只能跟随：soul 先立 `D-NN` 并另出 `*-v2`，本仓禁绕过、禁自行升版 | soul「契约列车」四步锁步 |
| 未知 `asset_kind` / `sanbao_bucket` / `engine_interface_version` / 高版本 `contract_version` | **拒收并报错**（现行是「不授权但仍接收」，方向对但语义不足） | soul Fail-Closed 条款 |
| `required_calculators` 未绑定或 `formula_version` 漂移 | 该行退出候选草稿，置 `explicit_gap` | HR-23 |
| 撤权（`revoke_authorization`） | 即时传播、零宽限期，产影响清单；在途未派发步骤拦停（本仓无连接池则声明等价物缺失） | HR-27 |
| 18 条脱敏规则集变更 | sanitizer 规则序列与契约三元组全等断言 FAIL，feed 冻结在上一已裁快照 | HR-32 |

### 6.6 这套治理系统自己怎么被管住（反失效）

1. 任何新增治理步骤**必须以无条件 gate 步骤进入**（缺脚本 = FAIL），并同步进 CI（CI 直接调 `gate.py --full`，不再手写第二份清单）。
2. 每条 gate PASS 必须落库并携带被测冻结三元组，否则在台账里视为「未运行」。
3. 每个新 checker 至少一条**负例**（故意漂掉的 pin SHA、故意加的禁词、故意缺的 PlanItem 字段），证明它真的会 FAIL；门禁脚本自身纳入 pyright 与治理单测（沿用本仓既有 `npx --yes pyright@1.1.411 …` 清单）。
4. 落点纪律：映射件不得叫 `docs/contracts/*-stable.md` 冒充契约立法——本仓无契约立法权，正式件一律 `*-draft-*` 进 `drafts/analysis/`，转正需 soul 裁决（见 §5.3 落点说明与决策点 4）。
5. `WF/docs/adr/ADR-0001..0026` 与 soul `D-NN` 平行不互通：凡涉及跨仓契约语义的 ADR 必须引用 soul 的 `D-NN` 或标注「本仓内部决策，不构成对端契约」，**禁止用 ADR 给对端立法**。

## 7. 存量晋升判断

### 7.1 四档结论（数量级）

`[事实]` 计数全部来自 `WF/layout/skill_runtime_registry.yaml` 与 `WF/src/backend/app/data/market_catalog.json` 实测（259 total / 74 typed / 72 entrypoints / `network_access` denied 43·restricted 31·unknown 185 / `with_eval_reports` 23 / `with_automated_tests` 75 / `approval_required` True 70·False 4·null 185）。**注意：四档全部以 `skill` 或 `tool_service` 身份晋升，无一档以 `workflow` 类晋升。**

| 档 | 规模 | 判据 | 需要的动作 |
|---|---|---|---|
| **A 可直接登记为 soul 候选供给**（补元数据即可，无需重做） | **41 条** | `executable` + `typed` + `network_access=denied` + `risk ∈ {low,medium}` ⇒ 天然满足 `read_only` 封顶、原子挂载与弃权负例（`s5_contract_harness` 已断言空输入违规 + 缺授权被拒 + 网络硬阻断子进程 import） | 走 G1 全验收（WP-17）；补 `capability_id`/`seat_ids`/`pinned_version` 三列 |
| **B 需先改造再登记** | **31 + 33 条**（有重叠） | 31 条含 `external_provider_request`/`external_network_request` 副作用；33 条 `approval_required=true` 但本仓无对应权限模型 | 改造成只读或「草稿建议」形态并声明对账通道（WP-18/WP-10）；未改造前行停 G2 |
| **C 需重做或本周期不供给** | **8 条 `workflow-*` + 185 条 unclassified 纯文档 + 3 个资产类整类** | `steps` 全缺且四套表示未收敛；185 条无任何有效权限声明（其中仅 23 条带 eval 报告可作 M2 起点）；`workbench`/`knowledge_base`/`extension_package` 无实物 | workflow 类判不可供给（WP-09 分型为 document）；185 条进 G3 候选台账（M0 隔离池等价物 = `under_review_skill/`）；三类整类 `not_applicable`（WP-19） |
| **D 立即可产出的非资产件**（最高性价比） | **53 席归属映射** + 1 个 canonicalJson + 1 套 pin 件 | `presets/experts/` 53 文件名与 soul `seat_id_pattern` 同集、三席别名逐字一致 ⇒ 只缺机读字段 | WP-05 + WP-06；这是本仓相对其它外源仓唯一的「零语义争议适配点」 |
| **需合并（不新增件，就地改造）** | 4 条 `routing.py` 模板、17 行 graph 路由、8 份生成手册 | 三者都是 a 源的重复表示 | 合并为单一真源的生成投影（WP-09），`build_workflow_skills.py` 改消费 stage 语义 |

### 7.2 抽样证据（逐条可复核）

| 样本 | 实测 | 用途 |
|---|---|---|
| `WF/skills/cbec-customer-voice-analyzer/` | typed `input_schema` 含 `additionalProperties:false`、带 `tests/test_contract.py`、已进 gate 第 19-22 项、且属唯一有字段级执行报告的 VOC 家族 | A 档 + 首批 supporting 提交的代表（`[事实]` soul 首链必需是 `voc-opportunity-insight`/`user-sentiment-analysis`/`data-collect`，本仓只能以 supporting 提交并披露「非 Store 工作流」） |
| `WF/skills/workflow-market-selection/`（8 份之一） | 磁盘只有 `SKILL.md`；registry `contract.status=summary_only`、`executable=false`、五个 `declaration_sources` 全 `default_fail_closed`；生产 `/api/market/v1/skills/workflow-market-selection/SKILL.md` 返 **404**；route-bench 1313 用例中作 expected/negative 命中 **0** | C 档：workflow-as-document，且与成员技能 `cbec-market-insight-selector` 触发词高度重叠（补用例即 hit@1 回归的根因） |
| `WF/skills/amazon-prelaunch-ad-budget/` + `amazon-prelaunch-margin-check` | 保本/毛利口径以 SKILL.md 散文表达；`WF/skills/_shared/ecom_kpi.py` 全走 pandas 浮点；全仓无 `calc-*` 与 `formula_version` | B/C 档：命中四类计算但未绑定核算器 ⇒ 未补前一律 `explicit_gap` |
| `WF/src/backend/app/adapters/{amazon,reddit,youtube}.py` | 只读拉取、经 `core/config.py` Settings 取凭据、既不在 catalog 也不在 registry（无身份）；soul 拦停记录「adapters 默认 mock」 | A 档（tool_service）：本仓唯一可直接晋升的实物，但须先给身份 + 显式声明无写副作用 + MOCK 边界披露 |
| `WF/presets/experts/AGT-006.md` | 列 15 条已安装技能名 + 「待物化供给（pending_supply，不可调用）」段；反向 skill→seat 索引不存在 | D 档：单向 prose → 需反转为机读 `seat_ids`/`duty_slot_ids`；`pending_supply_count=224` 是**待建能力位**而非「成员已删除」 |
| `WF/eval/routing-bench.json` | `n_skills=249`、`generated_at 2026-12-07`（catalog 已 259）；`hit@1=0.9581` 仅在 `expert_scoped_filter` 下，`raw_global=0.9033` 已低于本仓 0.94 线 | 分母漂移 + 触发证据两难的量化根据（决策点 3） |
| `WF/docs/reviews/capability-map-and-backlog-20261214.md` | `status=stable`、`updated 2026-12-20`，但全文对 `D01-01..D10-12` 形态 ID **0 命中**、BVS-/CVS-/OperatingScope 各 0，仅一行提 53 席 | HR-49 缺失的直接证据：本仓所谓「能力图谱」与 soul 108 能力轴无 join 键 |

### 7.3 soul 已登记的对外口径（不可忽略的天花板）

`[事实]` `SOUL/docs/integration/sage-repo-contribution-pointer-stable.md` §`sage_workflow` 复核后：`supporting` 3 条（`D08-10` 编译器与 `--check` 门禁、`D10-07` fail-closed step runner、`D08-03` Policy Gate）、`context` 1 条（`D10-04`）、`none` 7 条（`D02-01`、`D03-08`、`D04-04`、`D05-01`、`D06-09`、`D08-11`、`D10-05`），无 candidate 幸存。
`[推断]` 三点直接约束第 7.1 的量级：① soul 承认的本仓强项是**治理 machinery**（编译器/gate/Policy Gate），与本方案「能力输入后台」定位吻合，故 D 档（非资产件）优先于 A 档扩量是对的；② 本仓引以为豪的 `bm25_search.py`（`D06-09`）与 `presets/experts`（`D05-01`）在 soul 侧已被判 `none`/「只供方法与检查表」，**不得把 259/53 的规模当作供给资本**；③ 首批提交集应从 D 档 machinery 与 A 档 41 条入手，而非从叙事规模最大的技能目录入手。

## 8. 风险与不做清单

### 8.1 风险（按可损害性排序）

| # | 风险 | 证据等级与影响 | 缓解 |
|---|---|---|---|
| R-01 | **身份未确权 ⇒ 全部对外动作悬空**：soul 正式层已把本仓定为外源池 T1、candidate 归零、`not_in_selected_matrix`、非契约对象；外部供给通道 DEV-10 P-06 排第三波 | `[事实]` 若最终裁「并入 P 候选池」或「仅 Store 上游数据源」，WP-06 台账字段口径与 WP-17 登记动作需重做 | Wave-1 全部包设计成「无需对端授权即自闭合」；binding 草稿不提交对端；先走 WP-01 提案 |
| R-02 | **措辞债先于技术债**：README「independent / complete closed-loop」、catalog `trust=verified`、backlog「生产可用 6 项」、`min_sanbao_version=1.0.0` 都已越过 M2 上限 | `[事实]` 任何一次外部引用都会把自测读数当准入结论 | WP-03 优先降级；对外一律附分母（74/259、23/259）与「S/L ≠ M」注记 |
| R-03 | **签认闭环本仓无法自行闭合**：同一 AI 会话既制作又自测又宣布全绿，正落在 D-77 禁止项；且 soul 侧记录评审台 `is_staff` 实名数量本轮未核 | `[事实]` 真人缺位 ⇒ 对外效力被永久锁「自测级」；D-74 ⑤ 宿主签认门未闭合 | WP-16 落 8 字段空位 + `producer==verifier` 即 FAIL；接受「自测级」为过渡口径 |
| R-04 | **fail-closed 化会让 gate 立刻变红、时长翻倍**：72 份契约测试挂载后大概率暴露存量失败；backend-pytest 已占 gate 约 78%（213.58s / ~274s）；pin 校验器若强依赖本机 soul checkout，在 CI 直接不可运行 | `[推断]` 从 fail-open 翻成 fail-all 同样致命 | 预留回归预算；无契约目录按「显式 skip + 打印原因」实现；不可为绿灯回退 fail-open |
| R-05 | **两类从零建的重投入可能不被消费**：四核算器（soul 侧全生态仅 1 个）与 K0-K8 分级/`.sagepack` 签名（对端无远程通道）；`formula_version` 权威归属（Python vs 桌面 TS）未裁 | `[事实]` 双方共同缺口，非本仓短板 | 先做 1 件 `calc-margin-roas` 打通契约与弃权形状（决策点 8）；三类资产整类 `not_applicable` |
| R-06 | **脱敏改造会打破本仓自有检索与前端**：catalog 144 条 `experts/recommended_experts`、`scenario_key`、`sanbao_alias` 被剥离后，`/market` 与 Sanbao 侧展示同时受损；`presets/experts`、`presets/playbooks` 是结构性暴露 | `[事实]` 改动面大于一次序列化补丁；且 soul 要求服务端物理剥离，不可用 UI 隐藏替代 | 先出「剥离前后命中与展示差异清单」再改；内部保留 ID，对外走 alias；分两步（feed 出口先行、前端随后） |
| R-07 | **D-76 冻结基线依赖对端**：本仓无 `d8b04e2`/`abc5ce6` 引用，无合成租户与 4 角色夹具 ⇒ 跨租户/撤权/断连负例在本仓无从构造 | `[事实]` HR-44 只能接住登记字段，实跑等对端 | 台账里标 `blocked_upstream` 而非 PASS |
| R-08 | **工作流层是「判定不可供给」而非「待修字段」**：`steps` 全缺 + 远程只物化单文件 + 客户端明示无代码执行权限 + 专家维度无远程通道 | `[事实]` 即使升到带 stage 的 SoT，对端仍无法执行 | WP-09 只建形状；对外永不停止 `not_registered`，除非先立推翻 ADR-0026 的新 ADR |
| R-09 | **归口未完成前扩量＝把治理债转给 Store**：185 条 unclassified + 184 条 `CATALOG_UNASSIGNED`（且该数字在 backlog 176 / CLAUDE 184 / S0-S6 文档 7 三处漂移） | `[事实]` S4=blocked 是编排语义硬前置 | 首批面收敛到 41+3；数字以 registry 重算为唯一值 |
| R-10 | **发布链路自身断点会掩盖适配成果**：生产 251 vs 本地 259、`workflow-*` 404、`lru_cache(maxsize=1)`、版本区间 | `[事实]` 既有故障面，非本方案新增 | WP-08 一并修；否则外部只看到「供给不可用」 |
| R-11 | **canonicalJson 字节级一致有隐性失败面**：若 soul 夹具未覆盖 Unicode 转义、数字格式化、空容器、键序，本仓实现可能「对已知夹具全绿、对未来 payload 判错」 | `[推断]` 只在真机验收暴露 | 以夹具向量逐项固化并向对端索取算法规范（决策点 8 附带） |
| R-12 | **台账落库与本仓测试隔离冲突**：15 表模型跑在 `LUTE_TESTING=1` 临时库；把「一次真实准入运行」写成持久留痕需决定持久库归属与脱敏（准入数据含候选品牌词与私有上下文） | `[推断]` 处理不当会把噪声写进证据链 | WP-11 先定持久库与脱敏规则，再落库 |
| R-13 | **本仓自评器失真外溢**：`assess_s5` 与 enforcer grep 若先扩供给再修，独立复验会推翻本仓全部自述 | `[事实]` 与 soul 证据红线同型 | WP-03 排在任何扩量之前 |
| R-14 | **净室污染面**：`WF/sources/paper2skills/`、`WF/sources/asset-alignment/` 是外部素材目录，`market_compiler.py` 的 `EXCLUDED_BUNDLE_TOP_DIRS` 现只排除 `tests`/`eval-reports`/`.skill-meta`/`__pycache__`/`.doctor-backup`；包体若间接引用 `sources/`，Gate1 直接一票否决 | `[事实]` 需扫描验证，本轮未逐包核 | WP-12/WP-17 前加一条 bundle 路径守卫（`sources/` 一律排除并进 gate 断言） |

### 8.2 不做清单（明确放弃，附一句理由）

1. **不实现工作流执行引擎**，不接 Temporal/编排运行时 —— 运行真源属 Store/桌面（D-74 桌面垂直切片 2）。
2. **不签发 AccessPlan、不产 Receipt 上报** —— 属 Store 与宿主；本仓只产 PlanItem 输入件。
3. **不自建账务/租户体系** —— Wave 3 企业控制面职责，自实现即造平行账务（HR-26 记 `not_applicable`）。
4. **不建第二套注册表 / 第二套专家目录 / 第二套 Store** —— soul 红线，且本仓已有 registry+catalog 双份已属风险。
5. **不改造内部精炼台充当 workbench** —— 物种不同，为凑六类改造即制造假供给。
6. **不在本周期申报 `knowledge_base` / `extension_package`** —— 无实物、对端无远程通道。
7. **不推翻 `ADR-0026`**（graph routes 不导出为工作流）—— 需新 ADR + 对端可执行通道，二者皆无。
8. **不做 `/api/supply` 新端点**，除非 Store 指名成为消费者 —— 本仓已被 soul 拦停「自造端点零调用方」。
9. **不批量重写 259 份 SKILL.md 正文** —— Frontmatter 缺口走映射层，不动正文（C5 裁决）。
10. **不新增 soul `D-` 编号、不新增顶层目录** —— soul GATE_3 拦截 ≥87；本仓根目录极简纪律。
11. **不做 QoderWork 副本回收** —— 已作废（C11）。
12. **不追求 259→对外目录的数量扩张** —— 当期可供给面是 41+3，扩量在归口与验收之前即违 CON-01。

## 9. 待用户拍板的决策点

> 每个决策点给「问题 / 选项 / 推荐 / 不拍的代价」。**推荐项之外不预设默认值**：本仓现行纪律禁止用隐藏默认值代替裁决（HR-50）。

**D-P1 本仓身份是否向 soul 提「能力输入后台」晋升案？**
- 选项：① 提「第七仓 / 独立 Store 能力输入后台」并申请第 4 份 `contracts-pin` consumer；② 提「Store registry 上游数据源」，由 Store 侧代为契约对账；③ 不提案，接受现裁定（外源池 T1、candidate 归零）只做本仓自治；④ 并入 `paper_to_skills` 候选池（资产挂 P 仓名下）。
- **推荐 ①+② 并行提（一案两档）**：先以「Store registry 上游数据源」取得可立即开工的最小身份，同时按 D-61 同规格附「第七仓」晋升条件（许可闭合 + 源版本冻结 + 三查记录），编号由 soul GATE_3 分配（本仓不代编号）。
- 不拍的代价：WP-17 之后全部悬空；第 5 节 20 个包对外效力为零，只是自我治理投资。

**D-P2 工作流单一真源选哪层，8 条 `workflow-*` 长期怎么定位？**
- 选项：真源 = `presets/workflows.json` 升 v2 / 扩 `graph-route-map.csv` 到全目录 / `routing.py` 的 4 条升为主键；定位 = 永久 `workflow-as-document` / 补 steps+typed+entrypoint 升 `executable`。
- **推荐：真源 = `presets/workflows.json`（形状对齐本仓已有 `sanbao-preset-catalog-rfc-v1.md` 的 `workflowStages`），8 条永久 document，`routing.py` 与 graph 路由降为投影，本期不推翻 ADR-0026。**
- 不拍的代价：四套表示继续并行漂移，WP-09/15/17 无法定主键；任何「已可供给工作流」的对外表述都构成虚假声明。

**D-P3 8 条 `workflow-*` 的触发证据：补用例还是声明不可路由？**
- 事实约束：现 `hit@1=0.9581` 依赖 `expert_scoped_filter`，`raw_global=0.9033` 已低于本仓 0.94 线；8 条手册与成员技能触发词高度重叠（`workflow-market-selection` vs `cbec-market-insight-selector`）；补用例即大概率门禁转红，不补则「0 用例充当通过」被 soul 判负 —— 这是本方案唯一的「满足要求即自伤」两难。
- **推荐：路径 B —— 显式声明「不可路由资产」并让 `build_routing_bench.py` 机读排除出分母（排除清单在 gate 报告可见），同时把作业方法层证据改挂在成员技能（259 份 SKILL.md 的正例/hard_negative 已存在）**。
- 不拍的代价：`n_skills` 继续停在 249、分母漂移每月复现一次；或门禁红后被人情化放宽，动摇整条路由治理可信度。

**D-P4 Frontmatter 双规范走映射层还是正式升版？映射件落哪？**
- 选项：映射层（259 正文不动，四字段进台账）/ 正式升 `docs/universal-skill-schema.md` 并同步 soul 契约版本 / 长期双写（soul 明文不允许）。落点：`WF/docs/api/`（推荐）/ 新建 `WF/docs/contracts/` / `drafts/analysis/`。
- **推荐：映射层 + 落 `WF/docs/api/`（并在 `docs/repo-layout.md` 顶层矩阵补定位行）；但 `network_access=allowed` 的三处内部不自等立即自修**（属本仓自己的债，不需对端裁决；代价是 185 条 `unknown` 的晋升路径需重新定义）。
- 不拍的代价：`allowed` 与 `read_only` 上界长期矛盾，consumer test 第①类断言（枚举精确相等）永远写不出来。

**D-P5 三项 soul 侧未裁口径的回问（本仓不得自选）**
- ① **METHOD 证据态**：soul 定义了 METHOD 却在 108 矩阵中使用 0 次，本仓 259 份方法资产归 DESIGN/METHOD/GAP 未定；② **`GATE-ADM-7D` 双正文**：`CONTEXT.md` 与六类标准 §1.2 七维名不一致（soul 侧拟议以 `CONTEXT.md` + M09 为真源但未获批）；③ **`workbench` vs `tool_service` 归口歧义**（voc-workbench 同段既写 E90 又写「按 tool_service 描述符登记 M09」，二者在 `AssetKind` 中互斥）。
- **推荐：三合一写成一份回问件（`WF/drafts/analysis/` 或随 WP-01 提案附页），本仓草稿一律按「未裁」显式标注 + 采用 CONTEXT.md 版七维出草稿；裁决前对外读数一律附「S/L ≠ M」注记、本仓只声明 M0-M2。**
- 不拍的代价：270 行台账可能要按另一版语义整体重做（这是本方案最大的返工敞口）。

**D-P6 首批提交面与 `/api/supply` 端点的取舍**
- 选项：范围 = 一次性铺开 41+3+VOC 四家族 / 先做 1 条最小切片（登记→台账→binding 草稿→consumer test→签认空位）验证整链再扩量；端点 = 现在就开只读投影 / 待 Store 指名消费者再开。
- **推荐：最小切片（选 `cbec-customer-voice-analyzer`）+ 暂不开 `/api/supply`**，供给面先以离线台账 + 草稿交付（本仓已有 soul 拦停记录「自造端点零调用方」）。
- 不拍的代价：一次性铺开 44 条 × 六联单 = 264 份手工登记，且任何一栏语义变更即全量返工。

**D-P7 四方签认的具名真人由谁承担，过渡口径是否接受？**
- 事实约束：D-77 要求 producer ≠ verifier ≠ publisher 且不得同 AI 会话；soul 侧占位为制作 周健 / 独立验收 李梁；soul 分批稿同时记录「Sage-2.0 评审台 `is_staff` 实备人数本轮未核」。**这一点无法由方案本身解决。**
- **推荐：接受「本仓所有现存结论对外一律标注『自测级 · 证据上限 M2 · 未经独立验收』」作为过渡口径，并指定一名具名制作人（AI 起草须具名制作人）+ 一名非作者的真人验收方；真人到位前不产任何发布声明。**
- 不拍的代价：acceptance_ledger 永远填不满，全部 WP 停在 G1 门口。

**D-P8 四类确定性核算器的归属与推进粒度**
- 选项：本仓出 Python 纯函数 vs 桌面/Store 出 TS；`formula_version` 权威在谁手；一次性做四件 vs 先做 `calc-margin-roas` 一件打通契约与弃权形状。附带：向对端索取 canonicalJson 算法规范与完整夹具向量（R-11）。
- **推荐：先做 1 件（`calc-margin-roas`）+ 索取夹具向量 + 归属未裁前其余三件挂 `explicit_gap`；`ecom_kpi.py` 的 pandas 浮点路径与核算器划清边界（不混用）。**
- 不拍的代价：命中四类计算与全部合规/税率类 skill 一律不得进 AccessPlan，BVS-01/03 供给身份为零；或做出平行实现导致口径分叉（soul 侧同类现状也仅 1 个核算器）。

### 9.1 建议的执行次序（若全部按推荐）

```
先拍 D-P1 / D-P4 / D-P7（口径与责任） → 做 WP-02 → WP-03 → WP-04 → WP-07（安全与地基）
→ WP-05 → WP-06 → WP-08 → WP-09 → WP-10 → WP-11 → WP-14 → WP-15 → WP-19（对账与收口）
→ 拍 D-P2 / D-P3 / D-P5 / D-P6 → WP-12 → WP-13 → WP-16 → WP-17 → WP-18 / WP-20（供给面实质，全部待确权才可对外投递）
```

## 10. 裁定记录（2026-12-20）

用户裁定：**D-P1..D-P8 全部按本稿推荐选项拍板**。逐项生效口径：

| 决策点 | 生效裁定 | 直接后果 |
|---|---|---|
| D-P1 | 一案两档：先取「Store registry 上游数据源」最小身份开工，同时附「第七仓」晋升条件提案，编号由 soul GATE_3 分配 | WP-01 提案件已产出：`drafts/analysis/lute-identity-proposal-capability-backend-draft-20261220.md` |
| D-P2 | 工作流真源 = `presets/workflows.json` 升 v2；8 条永久 `workflow-as-document`；`routing.py` 与 graph 路由降为投影；不推翻 ADR-0026 | WP-09 可按此建模，不再有待定分支 |
| D-P3 | 路径 B：声明 8 条为「不可路由资产」，`build_routing_bench.py` 机读排除出分母，作业方法证据挂成员技能 | WP-15 按 B 实施；禁止以补用例方式制造 hit@1 回归后放宽门禁 |
| D-P4 | Frontmatter 缺口走映射层，不升本仓 schema；映射件落 `WF/docs/api/`；`allowed` 三处内部不自等立即自修 | WP-06/WP-14 可按此开工；`docs/repo-layout.md` 需补 `docs/api/` 定位行（随 WP-14） |
| D-P5 | 三项 soul 未裁口径以回问件形式提出，本仓草稿按「未裁」显式标注、采 CONTEXT.md 版七维出草稿 | 回问件已产出：`drafts/analysis/lute-soul-open-questions-draft-20261220.md` |
| D-P6 | 首批只做最小切片（`cbec-customer-voice-analyzer` 整链验证）；暂不开 `/api/supply`，供给面以离线台账+草稿交付 | WP-13/WP-17 的端点部分降级为离线校验件 |
| D-P7 | 接受「自测级 · 证据上限 M2 · 未经独立验收」为全部现存结论的对外过渡口径；制作人/验收方具名待用户填写（见下） | WP-03 措辞降级即刻执行；acceptance_ledger 真人字段置待填 |
| D-P8 | 核算器先做 1 件 `calc-margin-roas` 打通契约与弃权形状；向对端索取 canonicalJson 夹具规范；其余三件挂 `explicit_gap`；`ecom_kpi.py` 与核算器划清边界 | WP-12 缩窄为单件先行 |

**D-P7 待用户补充的真人名单**（本方案无法代填）：具名制作人（AI 起草须具名）一名；非作者真人验收方一名。soul 侧既有占位为 制作 周健 / 独立验收 李梁，是否沿用由用户确认。

**开工状态（2026-12-20 本会话）**：
- WP-02 完成：`scripts/gate.py` 步骤改无条件挂载（脚本缺失即 FAIL）、新增 `s5-contract-tests`（72 份全量挂载）与 `shared-tests`；`.github/workflows/ci.yml` 后端 job 收敛为 `python3 scripts/gate.py --full` 单入口；负例回归件 `layout/scripts/tests/test_gate_fail_closed.py`（9 例）绿。
- WP-04 完成：仓根 `contracts-pin.json`（consumer=sage_workflow，18 件逐文件 SHA，soul_commit 2dd55ce6）+ `scripts/repin_soul_contracts.py`（漂移即拒写）+ `scripts/check_soul_contracts_pin.py`（缺 soul 目录显式 SKIP；篡改/新增未锁文件 FAIL）；已作为无条件步骤 `soul-contracts-pin-check` 进 gate。
- WP-03 完成：`scripts/sync_docs_scale.py --check` 进 gate；S5 自证器扩至 72 个 executable 入口；四份权威文档回写并降级「自测级·上限 M2」。
- WP-07 完成：18 条脱敏规则镜像 + `skills/_shared/seller_sanitizer.py` 物理剥离（259 项目录 0 违规）；重编译 market_catalog；`seller-sanitization-tests` 进 gate。
- WP-05/06 完成：`layout/soul_capability_reference.v1.json`（108 能力/13 价值流/53 席）+ `layout/capability_supply_map.csv`（270 行×22 列）与校验进 gate。
- WP-08/09 完成：供给三态（declared/runtime/store）+ mtime 失效缓存 + `preset-workflows.v2` stages 语义 + `validate_workflow_single_source.py` 进 gate + ADR-0027（已提交 19e0d6fa 修正 registry/supply-map 漂移）。
- WP-10 完成：`app/services/state_mapping.py` + `docs/api/workflow-runtime-state-mapping-v1.json`（run/job/gate/plan 四表、CON-06 红线、not_applicable、ledger_domain）；timeout→`unknown`+`operation-reconcile-required`；`Idempotency-Key`（同键不重跑/冲突 409）；受控取消端点；`R[0-9A-Z]{9}` 兼容映射；typed handoff（JSON Schema 子集 fail-closed）；17 例测试绿。
- WP-11 完成：真实六道门禁准入运行落库（7 表 ≥1，6 门全 pass，每条 gate run bundle_sha256 与 revision 一致，metrics 带冻结三元组 `sage_commit=d8b04e2 / store_commit=abc5ce6 / wf_catalog_sha256`）；规则账本新增 `evidence` 列与 `rule_ledger.py`（UNRESOLVED/无理由 DROPPED/降约束 REWRITTEN 判失败）；`alembic/versions/20261220_0003` Expand-Only 迁移 + `alembic/README.md`（既有 `alembic/` 即迁移目录，不另建 migrations/）；`scripts/run_admission_trace.py` / `scripts/verify_admission_ledger.py`（进 gate，CI 无 DB 显式 SKIP）；台账分域与脱敏声明 `docs/api/admission-ledger-domain-declaration-v1.md`；10 例测试绿。
- 待做：WP-12（确定性核算器单件 `calc-margin-roas`）、WP-13..20（按 §9.1）。
