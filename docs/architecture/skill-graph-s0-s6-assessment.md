---
title: Skill Graph S0-S6 现状评估与达标执行计划
doc_type: architecture-assessment
module: skills-governance
topic: agent-skill-graph-scales
status: active
created: 2026-08-21
updated: 2026-12-20
owner: self
source: human+ai
---

# Skill Graph S0-S6 现状评估与达标执行计划

## 结论

截至 2026-12-20，本项目的 Skill Graph 只有 **S0 Catalog Integrity 达到本地门禁**；S5 Governance 自 WP-03 起覆盖全部 72 个 executable 入口并由 `skill_runner.py` 在派发前强制 registry policy（仍为 `partial`，不得读成生产验证）。S1 已有 1 个经人工复核的真实请求：raw lexical baseline 未召回目标 Skill，已确认的双层 context policy 能将该请求路由到目标 Skill，但样本量只有 1 且业务阈值未批准，因此仍为 `partial`；四个 VOC Candidate 已补齐 typed contract、显式 runtime policy、deterministic contract tests、字段级 schema 校验和可重现的 L2 execution report。S2 已把该真实请求接入来源 digest 锁定的 paired review manifest；四 Skill/四样本计划已获用户确认，CBEC 已采用 Momcozy 吸奶器跨平台竞品购买决策旅程方向，锁定 Elvie、Willow、Medela 作为竞品，并批准匹配政策、产品形态、美国市场基础双边套装税前品牌标价/MSRP USD 190–280 的价格带，以及 Momcozy V2 Pro、Elvie Stride、Willow Sync、Medela Pump In Style Hands-free 四个代表型号。三类公开只读来源**类别**、去标识化和 URL/日期/品牌/型号溯源约束，以及 4 品牌 × 3 渠道 × 每格 10 条、目标且上限 120 条的定性配额已批准；该配额不具统计代表性，不得推断市场占比或问题发生率。平台级只读核验已形成 24 个 Primary/Backup 入口：22 个公开候选、2 个 Walmart 人工候选、0 个 `reference_only` 入口；条件式平台 allowlist 已批准为 `approved/partial/partial_no_go`，只确认来源入口分类，不授权采集或采样。新的官方政策 benchmark 覆盖 9 个 profile，结论为 `completed/verified_no_go`：当前 Agent 可执行采集 route 为 0，Best Buy/Reddit/YouTube 仅是未获授权的条件式 API 候选；Pumping Essentials Willow Sync `PEG25`、`4.1 / 68` 已获批并替换原 Willow 官网 Backup，但严格限于 metadata-only，过滤后配额仍未验证。授权路线决策工件现为 `approved_strategy_only_no_external_authorization`：`adopt_metadata_only` 与 `platform_specific_multi_route` 路线选择/顺序均已批准，`acquisition_route_decisions_ready=true`。YouTube、Reddit、电商三份 packet 已按 `local_prepare_only_no_submission` 在本地生成并由 receipt 锁定，`authorization_packet_preparations_ready=true`；请求方已按 `content_only_no_submission` 口径批准三份内容，YouTube `applicant_entity_type` 已确认为 `organization`、`applicant_country_or_region` 已确认为 `美国`，`youtube_applicant_entity_type_confirmations_ready=true`、`youtube_applicant_country_or_region_confirmations_ready=true`。组织名称、正式业务、法务/隐私、采购和平台审批仍未记录，申请提交数和可执行 route 仍为 0。它仍只是 `LO-S-synthetic` intake template，尚未产生 CBEC 真实样本，真实覆盖仍为 1/4 Pilot Skill。Provider 范围、共同 prompt contract 与业务 rubric 均未批准，no-Skill/single-Skill 真实执行为 0/2、人工盲评为 0/1；因此仍为 `blocked`。首批 `voc-comment-analysis` 继续保持 `candidate`，不得表述为已激活或已具备生产 Agent 价值。

S0-S6 是本项目综合行业实践形成的内部评估模型，不是外部正式标准。每个 Scale 的结论由 `layout/scripts/evaluate_skill_graph_scales.py` 只读生成；未知值不按通过处理。

## 结论口径

### 状态

| 状态 | 含义 |
|---|---|
| `meets_local_gate` | 当前本地静态/fixture 门禁通过；不代表 production |
| `partial` | 已有部分能力或观测字段，但没有完整达标证据 |
| `blocked` | 已确认缺少必要前置条件 |
| `not_evaluated` | 没有足够的真实样本或结果数据，不能判断优劣 |

### 证据等级

| 等级 | 本文使用方式 |
|---|---|
| L0 | 未验证业务效果；没有真实样本或结果证据 |
| L1 | 当前文件、代码、Registry 或只读静态检查 |
| L2 | 本地生成校验、fixture、dry-run、单元测试或一致性门禁 |

L2 不能被升级描述为生产验证；本轮没有 provider call、真实发送、部署或生产变更。

## S0-S6 当前矩阵

| Scale | 问题 | 当前状态 | 证据 | 关键事实 | 当前门禁 |
|---|---|---|---|---|---|
| S0 Catalog Integrity | 能否可靠索引、版本化、追溯？ | `meets_local_gate` | L2 | 259 catalog / 259 Registry / 259 unique graph Skills；262 node rows（78 graph-scoped + 184 `CATALOG_UNASSIGNED`）；84 edges；17 route rows、4 个命名 route；unresolved 0；分母由 `scripts/sync_docs_scale.py --check` 强制 | 继续阻断 digest、membership、endpoint 漂移；184 个 `CATALOG_UNASSIGNED` 待人工归图 |
| S1 Trigger & Search | 请求能否找到正确 Skill？ | `partial` | 真实请求 L1；fixture/API 回归 L2 | 1 个 reviewed real case：raw lexical Recall@5=0.00；`voc-comment-analysis` context policy Recall@5=1.00、forbidden-any-hit@5=0.00；通用模式裸内容先澄清；5 个 draft fixture Recall@3=1.00、forbidden-any-hit@3=0.00；阈值未定 | 扩充真实正例/反例/歧义例；审批误触发成本阈值 |
| S2 Execution Quality | 找到后能否提高任务成功率？ | `blocked` | L2 fixture；真实输入 intake L1；平台元数据与官方政策 L1；CBEC 方向 LO-S | VOC 4/4 有入口、typed contract、自动测试、字段级校验和 current report；CBEC 品牌、竞品、匹配政策、产品形态、USD 190–280 计价口径、四个代表型号、三类来源与 4×3×10=120 定性配额已定；24 个平台入口 allowlist 为 `approved/partial/partial_no_go`；Pumping Essentials 已获批为 Willow metadata-only Backup；9-profile 政策 review 为 `completed/verified_no_go`，Agent 可执行 route 0；平台分治已获 strategy-only 批准，三份 packet 已本地准备且请求方 content-only 复核通过；YouTube 主体类型已确认为 `organization`、申请国家或地区已确认为 `美国`，组织名称及正式业务/法务/采购与外部执行仍未授权；真实输入 1 个、覆盖 1/4 Skill、paired arms 0/2、盲评 0/1 | 下一门禁仅本地确认 YouTube 申请组织法定名称，不记录联系人也不提交；后续再逐项补齐正式审批、申请前置项与实际许可，并单独审批 10 条小样本协议、真实输入/prompt/rubric/Provider 后执行 paired blind review |
| S3 Efficiency | 质量不降时是否节省资源？ | `partial` | L1 | 存在 `duration_ms`、`tokens_used`、`latency_ms`；没有 p50/p95、cost/success 或 cache 数据 | S2 不回退前提下记录候选数、加载上下文、成本、时延和成功 |
| S4 Composition | 多 Skill/Agent 能否可靠协同？ | `blocked` | L2 | 试点跨 2 个 curated graphs；1 个 Skill 未归图；只有 DVA↔DSS parallel edges；VOC route 0 | 人工归图 + 明确 route + 单 Agent/组合对照与 handoff 验证 |
| S5 Governance | 是否最小权限、安全、可审计？ | `partial` | L1；声明回归 L2 | 显式 policy 覆盖全部 72 个 executable 入口（不是早期 4 个 pilot）；discovery Registry consumer 1，execution enforcer 1（`skill_runner.py`，WP-03 起按 import+策略字段+拒绝分支识别）；负向授权测试尚未按职责槽覆盖 | 补齐四类合成夹具与逐能力判据后升 L2；M 级仍锁 M0-M2，S/L 不等于 M |
| S6 Business Reuse | 是否形成可持续业务复用价值？ | `not_evaluated` | L0 | business outcome artifact 0；可归因 KPI 0 | 明确 owner、baseline、窗口、审核时长/周期/复用/失败回灌指标 |

## VOC 试点当前图谱

```mermaid
flowchart LR
    subgraph G1[CBEC_SKILLS]
        CVA[cbec-customer-voice-analyzer]
    end
    subgraph G2[CBEC_CROSS_BORDER]
        DVA[da-voc-sentiment-analyzer]
        DSS[da-social-sentiment-tracker]
        DVA <-->|parallel| DSS
    end
    subgraph G3[CATALOG_UNASSIGNED]
        VSP[voc-single-post-intelligence-mining]
    end
    R["voc-comment-analysis route: 不存在"]
    CVA -.未编排.-> R
    DVA -.未编排.-> R
    DSS -.未编排.-> R
    VSP -.未编排.-> R
```

图中只表示当前 CSV 的显式事实，不把语义相似或候选关系画成依赖边。

## 已确认事实

1. `skill_runtime_registry.yaml` 与 catalog 当前均为 81 个 Skill，Registry source digest 无漂移，relationship unresolved 为 0。
2. `graph-node-map.csv` 有 84 个 graph-scoped nodes，覆盖 81 个唯一 Skill；7 个节点被隔离到 `CATALOG_UNASSIGNED`。
3. `graph-route-map.csv` 有 17 行 route 数据，归属于 4 个命名 route；此前文档中的“17 routes”是口径错误，已改为“17 route rows / 4 named routes”。
4. VOC 四个 Candidate 均有 `core.py` 或 `run.py` 入口，并已声明 typed contract 和完整显式 runtime policy；两类本地纯分析入口为 `low/denied/no approval`，LLM 单帖与可选社媒 API 为 `medium/restricted/approval required`。dependency-free validator 已对四份当前 schema 使用的受支持关键字执行字段级校验，并对未知关键字和远程 `$ref` fail-closed；该校验运行在测试/评估侧，不是 Runtime dispatch 强制或授权执行证明。
5. 四个 VOC Candidate 已增加结构化正/负触发声明；全仓覆盖为 4/81，仍是 Candidate 配置，不是业务效果证明。
6. 仓库内 5 个来源 digest 锁定的 draft fixture，从修改前 Recall@3=0.60、forbidden-any-hit@3=0.40，改善到 1.00 和 0.00；它们仍然不是用户真实请求。
7. 用户批准保存并标注首个 content-only 单评论真实请求；raw lexical baseline 的 Top-5 为无关 Skill，目标 `voc-single-post-intelligence-mining` 未被召回，Recall@5 与 Precision@5 均为 0.00。用户随后确认双层规则：已选择 `voc-comment-analysis` 时裸内容默认路由到单评论 Skill；通用对话中裸内容必须先澄清。该 context policy 对此单例的 Recall@5=1.00、forbidden-any-hit@5=0.00。
8. 四个 VOC Candidate 均已有自动化 contract test；合同测试 13/13、字段级 validator 单测 4/4 通过。`da-social-sentiment-tracker` 含既有回归在内 18/18 通过，测试中的 provider/network 路径均被替身阻断。
9. 两份 2026-04 的 legacy 静态报告已修复相对路径、门槛矛盾和推荐文案，并明确标为“未重新评分、非执行质量证据”；四个 Candidate 另有生成式 execution report，均锁定 benchmark 与 `SKILL.md` digest，当前无 stale/invalid report。
10. L2 execution benchmark 使用同一输入比较显式 `no-skill-pass-through` 与单 Skill：4 个 fixture 的 task success rate 为 0.00 / 1.00，single-Skill schema-valid rate 为 1.00，network/provider calls 均为 0。该结果只证明结构化转换和 fixture assertions，不证明真实任务成功率或业务价值。
11. `voc-execution-quality-review.yaml` 已把现有真实请求、active discovery benchmark、共同任务 prompt 和单帖 `SKILL.md` digest 锁定为 paired review intake；validator 会拒绝 stale source、双臂参数不一致、缺 artifact 的 completed arm、无 owner/rule 的假批准。四 Skill/四样本计划为 `approved`；CBEC 的 Momcozy 吸奶器跨平台竞品购买决策旅程作为 `LO-S-synthetic` planned intake 受校验，竞品范围已批准为 Elvie、Willow、Medela，匹配政策要求同形态、相近价位、每品牌 1–2 个代表型号；产品形态已批准为单主机/Hub、软管连接、双侧内衣内集奶杯的免手扶电动吸奶器，主机/Hub 放置位置保留为比较维度。价格带已批准为美国市场基础双边套装税前品牌标价/MSRP USD 190–280，并排除临时促销、保险价和组合包；代表型号已批准为 Momcozy V2 Pro、Elvie Stride、Willow Sync、Medela Pump In Style Hands-free。数据来源**类别**已批准为公开只读电商评价/Q&A、社区对比讨论、视频/社媒评论，必须去标识化并保留 URL/日期/品牌/型号溯源，禁止账号标识、PII 和登录后/私域内容。配额已批准为 4 品牌 × 3 渠道 × 每格 10 条、目标且上限 120 条，只用于 S2 定性执行评测；validator 会拒绝品牌/渠道错位、配额不平衡或统计代表性、市场占比、问题发生率主张。`voc-cbec-platform-source-availability-20260822.yaml` 锁定 24 个元数据级入口和 digest，条件式 allowlist 为 `approved/partial/partial_no_go`，其中 Pumping Essentials 已获批为 metadata-only Willow Backup；`voc-cbec-platform-policy-boundaries-20260822.yaml` 另行锁定 9 个官方政策 profile 与 Willow Backup 证据，结论为 `completed/verified_no_go`；`voc-cbec-acquisition-route-decision-20260822.yaml` 状态为 `approved_strategy_only_no_external_authorization`，三渠道平台分治的路线选择和顺序已由用户批准。`voc-cbec-authorization-packet-preparation-20260822.yaml` 以 digest 锁定 YouTube、Reddit、电商三份 `draft / approved_content_only_by_requesting_user / not_submitted` packet；YouTube `applicant_entity_type=organization`、`applicant_country_or_region=美国` 已按 L1 用户确认写入，组织名称未记录。validator 显示 `authorization_packet_preparations_ready=true`、`authorization_packet_content_approvals_ready=true`、`youtube_applicant_entity_type_confirmations_ready=true` 和 `youtube_applicant_country_or_region_confirmations_ready=true`，并拒绝 packet digest 漂移、主体类型或国家/地区字段向组织身份核验扩张、请求方 content-only 批准向正式业务/法务/采购批准扩张或外部提交权限扩张。`acquisition_route_decisions_ready=true`，但 `platform_source_availability_incomplete` 与 `platform_policy_boundary_no_go` 仍保留；来源类别、配额、allowlist、政策 review、路线策略或本地 packet 都不能冒充真实输入、平台许可或采样授权。当前真实输入仍只有 1 个、Skill 覆盖 1/4，因此触发 `sample_plan_incomplete`；paired arms 0/2、盲评 0/1，prompt/rubric 为 `proposed`，Provider authorization 为 `missing`。
12. `GET /api/chat/route-intent` 已先读取 `discovery_contexts.yaml`，并用 Runtime Registry 校验 context candidate；前端已提供“通用对话 / VOC 单评论分析”模式选择。现有四个静态 workflow 仍不包含 `voc-comment-analysis`。
13. discovery consumer 不等于 execution enforcement：`SkillRunner` 仍会扫描并动态 import `core.py`/`run.py`，且当前没有在 import/dispatch 前强制 Runtime Registry typed contract 或 policy。
14. `voc-skills-bundle/` 仍是正式 Runtime Registry 之外的便携快照，本轮未修改；四个正式 Candidate 的触发、contract、policy 与版本声明已与 bundle 内对应副本不再逐字一致。

## 合理推断

- 当前主要瓶颈不是 Skill 数量，而是发现、执行契约、权限强制和结果证据之间没有闭环。
- 在 S1 真实路由集与 S2 成功率基线建立前，增加更多 Skill 或 graph edge 更可能扩大混淆面，而不是稳定提升 Agent 价值。
- VOC 试点适合先采用“单 Agent + 动态选择 Skill”；只有独立数据源、权限隔离、并行收益或明确 handoff 被测出时，才值得拆成多 Agent。
- S3 的 token/时延下降只有在 S2 质量不下降时才算达标，否则只是降低成本同时损失结果质量。
- 首个真实失败证明 raw lexical ranker 无法从任意评论主题词稳定推断任务；显式交互 context 是比把 `court`、`judge` 等偶然内容词写入 Skill trigger 更可维护的控制面。

## 未验证项

- 多样化真实业务请求上的 Recall@K、Top-1、误触发率和 route order；当前只有 1 个失败样本。
- 双层 context policy 在更多 content-only、问句、混合语言和近邻歧义输入上的误触发成本；当前真实证据只有 1 例。
- 四个 VOC Skill 的端到端任务成功率，以及相对无 Skill baseline 的增益。
- 四个入口在 Runtime dispatch 前的字段级 schema 强制；当前字段级 validator 只运行于测试和 L2 fixture evaluator。
- 经人工复核的真实 no-Skill / single-Skill 同任务执行结果；当前只有 source-locked intake，尚无 Provider 输出或盲评结论，pass-through fixture 不能替代它们。
- 已批准来源类别与 120 条上限配额内尚未采集和人工复核的 Momcozy/Elvie/Willow/Medela 吸奶器真实脱敏数据；条件式平台 allowlist 仍为 `partial_no_go`，官方政策 review 已确认当前 Agent 可执行 route 为 0。Pumping Essentials metadata-only Backup 与平台分治路线顺序已批准，三份 packet 已本地准备并通过请求方 content-only 复核；YouTube 主体类型已确认为 `organization`，但组织名称、国家/地区、正式业务、法务/隐私、采购和平台批准仍缺失。YouTube/Reddit/电商路径仍缺适用授权与治理，各单元过滤后 10 条配额尚未证明；另外两个尚未确认方向的 Pilot Skill reviewed real input，以及业务方尚未批准的 prompt、rubric pass rule 和 aggregate decision rule。
- production Agent 是否会绕过 Registry；本轮只做了源码静态检查，没有生产运行轨迹。
- provider 成本、p50/p95、人工接管率和业务 ROI。
- `voc-single-post-intelligence-mining` 应归属哪个 curated graph；同步器不会根据名字代替人工决定。
- 是否将本轮候选触发、contract 与 policy 声明同步进 `voc-skills-bundle/`；同步前该 bundle 不应被描述为正式 Skill 的最新镜像。

## 达标方案与执行 TODO

### S0 — Catalog Integrity

达标定义：所有 active Skill 都能唯一索引；Registry 与权威源 digest 一致；graph endpoint、route reference、relationship 无悬空；未确认的语义归属必须隔离。

- [x] 生成 81-Skill fail-closed Runtime Registry。
- [x] 建立 graph node/edge/route 归一化与 provenance 校验。
- [x] 将 Registry、graph、benchmark、unittest、Pyright 接入本地/CI 门禁。
- [x] 新增 S0-S6 只读评估器，`--require-s0` 可阻断 S0 回归。
- [ ] 人工确认 7 个 `CATALOG_UNASSIGNED` 节点的归属；不得使用名称推断。
- [ ] graph membership 变更后重新生成 Registry，并复跑完整门禁。

### S1 — Trigger & Search

达标定义：在经人工复核的真实请求集上，同时达到 approved 的召回、精度、误触发和 zero-result 门禁，并按 `single_skill`、`multi_skill`、`agent_workflow` 分层报告。

- [x] 建立 benchmark schema、lexical baseline 和分 scale 指标。
- [x] 用户确认首批 workflow 为 `voc-comment-analysis`，保持 `candidate`。
- [x] 强制区分 reviewed real request、repository fixture 与 synthetic；fixture 不得进入 `active`。
- [x] 建立 5 个 digest 锁定的 draft repository fixtures，并完成修改前/后诊断。
- [x] 为四个 VOC Candidate 增加来自既有边界的 structured positive/negative triggers。
- [x] 导入并人工复核首个 content-only 单评论真实 case；记录 Recall@5=0.00 的失败证据，不对单样本过拟合。
- [x] 将双层规则落为 `discovery_contexts.yaml`：所选 VOC 模式默认单评论；通用模式 content-only fail-closed 澄清。
- [x] 在 discovery evaluator、后端 API 与前端模式入口复用同一规则，并保留 raw lexical 对照。
- [ ] 每个 Candidate 至少导入真实正例、明确反例、近邻歧义例；内容必须脱敏。
- [ ] `agent_workflow` case 必须人工标注 ordered `expected_route`。
- [ ] 由业务方确认误触发成本、acceptable top-k 和阈值；不能用拍脑袋数字。
- [ ] 根据失败 case 修订 structured positive/negative triggers，重新生成 Registry 后回归。
- [ ] 后续搜索实现记录 candidate score、拒绝原因和最终选择，不能只返回命中结果。

### S2 — Execution Quality

达标定义：四个 Candidate 均有 typed I/O、确定性 validator、成功/失败/边界测试；同一真实任务集上相对无 Skill baseline 有稳定增益。

- [x] 为四个 Skill 声明 `input_schema` 与 `output_schema`，先覆盖最小可执行字段。
- [x] 用 deterministic fixtures 验证四个入口的必填输入边界与顶层输出结构；metadata `typed` 不替代 conformance。
- [x] 为 3 个缺测试的 Skill 增加 deterministic contract tests；四个 Candidate 共 13/13 通过。
- [x] 为四个入口增加 dependency-free 字段级 validator；覆盖当前已声明 schema 子集，未知关键字和远程 `$ref` fail-closed。
- [x] 修复两份 legacy eval report 的 path provenance 与阈值矛盾；为四个 Skill 生成 digest 锁定的 L2 execution report。
- [x] 建立 no-Skill pass-through / single-Skill 的 4-case fixture 对照；明确禁止将其解释为真实业务增益。
- [x] 建立真实任务 paired review manifest 与 fail-closed validator；锁定现有用户样本、active benchmark 和 Skill digest，并逐项暴露授权/覆盖/执行/盲评 blocker。
- [x] 用户确认 `target_case_count=4`，要求四个 Pilot Skill 各覆盖 1 条 reviewed、deidentified real input。
- [x] 用户确认 `cbec-customer-voice-analyzer` 采用跨平台竞品购买决策旅程方向；以 `LO-S-synthetic` template 登记，不计入真实覆盖。
- [x] 用户将 CBEC 案例品牌/品类锁定为 Momcozy 吸奶器；该门禁当时不包含具体型号或竞品。
- [x] 用户批准 Elvie、Willow、Medela 作为 CBEC 案例竞品；该门禁当时不包含产品形态或具体型号。
- [x] 用户批准同产品形态、相近价位、每品牌 1–2 个代表型号的匹配政策。
- [x] 用户批准产品形态为“单主机/Hub + 软管连接 + 双侧内衣内集奶杯的免手扶电动吸奶器”；主机/Hub 放置位置作为比较维度，不作为排除条件。
- [x] 用户批准美国市场基础双边套装税前品牌标价/MSRP USD 190–280 的价格带；排除临时促销、保险价和组合包。
- [x] 用户在已批准价格带内确认每品牌 1 个代表型号：Momcozy V2 Pro、Elvie Stride、Willow Sync、Medela Pump In Style Hands-free。
- [x] 用户批准公开只读的电商评价/Q&A、社区对比讨论、视频/社媒评论三类来源；只保留去标识化文本与 URL/日期/品牌/型号溯源，禁止账号标识、PII 和登录后/私域内容。该门禁未开始采集。
- [x] 用户批准 4 品牌 × 3 渠道 × 每格 10 条的平衡定性样本配额，目标和上限均为 120 条；禁止用它推断统计代表性、市场占比或问题发生率。该门禁未开始采集。
- [x] 完成 4 型号 × 3 渠道 × Primary/Backup 的 24 个平台入口元数据核验；当前为 22 个公开候选、2 个 Walmart 人工候选、0 个 `reference_only` 入口。正文未落盘，样本配额未验证。
- [x] 用户审批条件式平台 allowlist；Walmart 保持 `manual_only`。该批准只确认来源分类，不授权自动采集或正文采样。
- [x] 核验 9 个平台 profile 的官方 Terms/robots/API/rate-limit 边界，并搜索 Willow 电商 Backup；结果为 `completed/verified_no_go`，Agent 可执行 route 0。
- [x] 用户批准 Pumping Essentials `PEG25`/`4.1 / 68` 仅作 metadata-only Willow Backup；inventory 已替换并锁定 digest，不授权正文、自动化或采样。
- [x] 完成授权路线对比与红队复核；推荐 YouTube 官方 API、Reddit 商业许可、电商逐来源权利核验的 `platform_specific_multi_route`。
- [x] 用户批准平台分治的路线选择与顺序，范围为 strategy-only；没有外部提交、账号/API Project、凭证、connector 或正文授权。
- [x] 用户批准并完成本地 prepare-only 的 YouTube、Reddit 与电商 authorization packets；三份草案和 receipt 均已 digest 锁定，未发生外部动作。
- [x] 请求方按顺序批准三份 packet 内容；范围为 `content_only_no_submission`，不等于正式业务、法务/隐私、采购或平台批准。
- [x] 仅本地确认 YouTube 申请主体类型为 `organization`；当时未记录组织名称或国家/地区，未授权任何外部动作。
- [x] 仅本地确认 YouTube 申请组织的国家或地区为 `美国`；未记录组织名称或联系人，未授权任何外部动作。
- [ ] 仅本地确认 YouTube 申请组织法定名称；不记录联系人，不授权任何外部动作。
- [ ] 取得平台书面许可或满足合同、用途、凭证、配额及保留/删除控制的官方 API route。
- [ ] 在正文采样前审批 10 条小样本协议：选择规则、去标识化、去重、限速、失败停止、人工复核与 provenance。
- [ ] 业务方批准共同任务/no-Skill prompt、各 rubric `pass_rule` 与 aggregate decision rule。
- [ ] 明确批准 Provider、model、endpoint class、最多调用数、总 token 预算、数据范围与授权有效期；缺一项不得调用。
- [ ] 为尚未覆盖的三个 Pilot Skill 导入 reviewed、deidentified real input。
- [ ] 在相同 Provider/model/parameters 下各执行 no-Skill 与 single-Skill arm，并生成 digest 锁定的调用/输出 artifact。
- [ ] 对隐藏 arm 身份的输出完成业务盲评，记录 paired preference、critical errors 和最终 gate decision。
- [ ] S4 route 确认后增加 workflow 对照；当前不能虚构组合路径。
- [ ] 定义 evidence completeness、instruction adherence 和输出 validator。
- [ ] 只允许 fixture/local smoke；S5 完成前不得进入 shadow 或 live。

### S3 — Efficiency

达标定义：S2 不回退，同时在固定样本与版本下改善至少一个经过业务确认的资源指标。

- [x] 已存在 `duration_ms`、`tokens_used`、`latency_ms` 基础字段。
- [ ] 增加 trace ID、Skill version、candidate count、loaded Skill count/context tokens。
- [ ] 记录 p50/p95、tokens、cost/success、cache hit、retry、人工接管。
- [ ] 固定模型、样本、版本后比较 direct-load 与 retrieve-then-load。
- [ ] 质量低于 S2 门禁时，任何成本下降都判为不达标。

### S4 — Composition

达标定义：人工确认 route 和边语义；组合执行相对单 Agent 基线提高成功率或时延，且 handoff、并行合并和失败恢复可验证。

- [ ] 人工决定 `voc-single-post-intelligence-mining` graph membership。
- [ ] 明确四个 Candidate 是互斥路由、并行分析还是顺序 handoff；不能因同属 VOC 自动连边。
- [ ] 若确需组合，新增一个可追溯的 `voc-comment-analysis` route。
- [ ] 定义每个 handoff 的 typed artifact，而不是传递任意 dict。
- [ ] 测试缺节点、上游失败、部分成功、重复工作和合并冲突。
- [ ] 与“单 Agent + 动态 Skill”基线比较；没有实测增益则不拆多 Agent。

### S5 — Governance

达标定义：请求可见 Skill 是身份/租户/环境/审批的授权投影；执行前确定性校验版本、contract、tools、network、side effects；完整记录拒绝和执行轨迹。

- [x] 四个 Skill 显式声明 `risk_level`、`allowed_tools`、`side_effects`、`approval_required`、`network_access`。
- [x] Registry 已增加 `declaration_sources`，区分“显式 deny-all”和“缺失后默认 deny-all”。
- [x] discovery 服务消费 Registry 仅用于校验 Candidate 名称；评估器单独记录该 consumer，不将其算作 execution enforcement。
- [ ] discovery 先做授权裁剪，未授权 Skill 不进入模型上下文。
- [ ] `SkillRunner` 在 import 前消费 Registry；`unclassified`、`unknown`、contract 缺失一律拒绝。
- [ ] 对文件写入、network、provider call 和真实发送建立逐类审批规则。
- [ ] 增加未知 Skill、越权 tool、网络拒绝、版本漂移、审批缺失的负向测试。
- [ ] 当前 backend 文件有其他未收口变更；runtime enforcement 应在确认整合边界后单独实施，避免覆盖用户工作。

### S6 — Business Reuse

达标定义：在明确 owner、baseline、时间窗口和同口径任务下，证明复用或周期/质量收益；失败能持续回灌 eval。

- [ ] 选择一个 workflow owner 和一个业务窗口。
- [ ] 记录 baseline：单任务人工时长、审核时长、返工率、吞吐量。
- [ ] 记录 pilot：同口径的周期、质量、人工接管、失败原因。
- [ ] 记录 Skill/route/version，避免把模型、人员或需求变化误归因于 Skill Graph。
- [ ] 统计复用率与 failure-to-eval conversion rate。
- [ ] 仅在 shadow/canary 证据通过后讨论 Activated；本轮不做生产激活。

## 执行顺序与依赖

数字 Scale 不是机械开发顺序。安全执行应遵循下列依赖：

| 顺序 | 工作包 | 前置 | 本轮状态 | 完成凭证 |
|---:|---|---|---|---|
| 1 | S0 评估器、policy provenance 与 CI 门禁 | 无 | 已完成 | evaluator JSON、Registry v1.1、75/75 governance tests、Pyright 0 errors |
| 2 | S1 来源门禁与 repository fixture 诊断 | 仓库示例 | 已完成 | 5 fixture、source digest、Recall/forbidden 前后对照 |
| 3 | S1 真实请求 intake 与 context policy | 业务样本与脱敏规则 | 进行中 | 1 个 reviewed real case；raw Recall@5=0.00，context Recall@5=1.00；阈值未定 |
| 4 | S2 typed contract/conformance + S5 policy declarations | 四个 Skill 边界确认 | 已完成 | Registry coverage 4/4、13/13 contract tests、schema/policy regression、Registry source digest |
| 5 | S4 graph membership 与 route 决策 | S1 路由边界、S2 contract | 等待人工决策 | curated membership、route diff、graph gate |
| 6 | S2 字段级校验与 fixture 对照评测 | contract、tests | 已完成 | 4/4 execution reports、no-Skill/single-Skill 0.00/1.00、network/provider 0 |
| 7 | S2 reviewed real-task paired gate | reviewed input、业务规则、Provider scope | 进行中 | 四 Skill/四样本计划已批准；24-entry allowlist 为 `partial_no_go`，Pumping Essentials metadata-only Willow Backup 已批准，9-profile 政策 review 为 `verified_no_go`，Agent 可执行 route 0；三渠道平台分治已获 strategy-only 批准，三份 packet 已本地准备且请求方 content-only 复核通过；YouTube 主体类型已确认为 `organization`，名称/国家及正式审批未闭合且未提交，过滤后配额未闭合，因此还不能提交 10 条采样协议；输入覆盖 1/4、arms 0/2、盲评 0/1，等待其余样本及 prompt/rubric/Provider 审批 |
| 8 | S5 runtime enforcement | policy 完整、backend 整合边界确认 | 待执行 | fail-closed integration tests |
| 9 | S3 shadow telemetry | S2/S5 通过、shadow 授权 | 未授权 | trace + aggregate report |
| 10 | S6 业务价值评估 | owner、baseline、窗口 | 未提供 | attributable outcome report |

## 当前需要人工决策的核心问题

以下决策会改变 graph、权限或业务门禁，不能由同步器代替：

1. `voc-single-post-intelligence-mining` 应归入 `CBEC_SKILLS`、`CBEC_CROSS_BORDER`，还是新建明确的 VOC graph？
2. 四个 Candidate 的关系是互斥选择、并行分析，还是有序 workflow？每条 edge 的业务证据是什么？
3. 后续哪些真实 VOC 请求可脱敏后进入 benchmark，谁负责 expected/forbidden/route 终审？
4. 错选 Skill 的损失模型是什么，由此决定 top-k、precision、forbidden-any-hit 门禁。
5. YouTube 申请组织的法定名称是什么？下一门禁只记录 `organization_identity`，不记录联系人，也不能扩张为外部提交。
6. S2 的 `target_case_count=4` 与四 Skill 各 1 条覆盖口径已经用户确认；共同任务/no-Skill prompt、7 个 rubric `pass_rule` 与 aggregate decision rule 由谁批准？
7. 本次 paired run 是否授权；若授权，需明确 approval ID、Provider、model、endpoint class、temperature、单次输出上限、最多调用数、总 token 预算、仅限哪批脱敏输入以及失效日期；不能以笼统的门禁授权替代这些字段。
8. S6 首个 KPI 优先优化审核时长、洞察周期、返工率还是复用率？基线 owner 和时间窗口是谁？

## 行业实践对照

| 行业证据 | 对本项目的约束 | 不应过度解读 |
|---|---|---|
| [Anthropic Agent Skills](https://www.anthropic.com/engineering/equipping-agents-for-the-real-world-with-agent-skills) 与 [authoring best practices](https://platform.claude.com/docs/en/agents-and-tools/agent-skills/best-practices) | metadata 先筛选、正文和资源按需加载；用 eval 修订触发 | 文档原则不能证明本项目真实召回或业务收益 |
| [OpenAI Tool Search](https://developers.openai.com/api/docs/guides/tools-tool-search) 与 [Agent orchestration](https://developers.openai.com/api/docs/guides/agents/orchestration) | 大能力池先检索后加载；默认从单 Agent 开始 | 不应因存在 graph 就默认拆多 Agent |
| [MCP Tools specification](https://modelcontextprotocol.io/specification/2026-07-28/server/tools) | 可见工具随授权变化，支持“授权投影优先于模型选择” | MCP 协议不会替项目执行 policy |
| [Skills over MCP WG](https://modelcontextprotocol.io/community/working-groups/skills-over-mcp) | 内部 schema 应保留适配层 | 工作组方向尚不能当作成熟统一 Skill Graph 标准 |
| [ToolScope](https://aclanthology.org/2026.acl-long.1573/) 与 [ToolRet](https://aclanthology.org/2025.findings-acl.1258/) | 重叠 Skill、检索质量会传导到最终任务成功，应联动 S1/S2 | 公共 benchmark 数字不能直接充当本项目阈值 |

## 运行与复核

```bash
python3 layout/scripts/evaluate_skill_graph_scales.py --require-s0
python3 layout/scripts/evaluate_voc_execution_quality.py --check
python3 layout/scripts/validate_voc_execution_review.py --check
python3 -m unittest skills._shared.test_json_schema_validator -v
python3 -m unittest discover -s skills/cbec-customer-voice-analyzer/tests -p 'test_contract.py' -v
python3 -m unittest discover -s skills/da-voc-sentiment-analyzer/tests -p 'test_contract.py' -v
python3 -m unittest discover -s skills/voc-single-post-intelligence-mining/tests -p 'test_contract.py' -v
python3 -m unittest discover -s skills/da-social-sentiment-tracker/tests -p 'test_contract.py' -v
python3 layout/scripts/evaluate_skill_discovery.py --validate
python3 layout/scripts/evaluate_skill_discovery.py \
  --benchmark layout/benchmarks/voc-comment-analysis-fixtures.yaml \
  --validate
python3 layout/scripts/sync_graph_runtime_maps.py --check
python3 layout/scripts/sync_runtime_registry.py --check
python3 layout/scripts/validate_graph_consistency.py
python3 -m unittest discover -s layout/scripts/tests -p 'test_*.py' -v
npx --yes pyright@1.1.411 \
  layout/scripts/sync_graph_runtime_maps.py \
  layout/scripts/sync_runtime_registry.py \
  layout/scripts/evaluate_skill_discovery.py \
  layout/scripts/evaluate_voc_execution_quality.py \
  layout/scripts/validate_voc_execution_review.py \
  layout/scripts/evaluate_skill_graph_scales.py \
  layout/scripts/validate_graph_consistency.py \
  layout/scripts/tests/test_runtime_governance.py
```

评估器只输出当前证据，不自动修改 Skill、阈值、graph membership 或 activation stage。
