---
title: Skill Graph 面向 Agent 的运行时治理架构
doc_type: architecture
module: skills-governance
topic: agent-skill-graph
status: active
created: 2026-08-21
updated: 2026-12-20
owner: self
source: human+ai
---

# Skill Graph 面向 Agent 的运行时治理架构

## 结论

当前仓库已经具备规模化 Skill catalog 和人工维护的业务图谱，但还不能把“有 Skill 文件”直接等同于“可安全自动执行的 Agent 能力”。第一阶段采用生成式 Runtime Registry、fail-closed 权限默认值和全图一致性门禁，先建立可靠控制面；触发效果、typed contract、风险分类和真实业务价值必须通过后续真实样本补齐。完整的 S0-S6 证据矩阵、达标定义和执行依赖见 [`skill-graph-s0-s6-assessment.md`](skill-graph-s0-s6-assessment.md)。

## 已确认事实（2026-12-20 本地快照；数字由 `scripts/sync_docs_scale.py --check` 强制）

| Scale | 当前证据 | 结论 |
|---|---:|---|
| Catalog | 259 个 active Skills | inventory 已统一 |
| Graph | 259 个唯一 Skills、262 node rows（78 graph-scoped + 184 `CATALOG_UNASSIGNED`）、84 条 edges、17 条 route rows（4 个命名 route） | active endpoint/覆盖一致；跨 graph 复用被保留；184 个未获归属节点隔离 |
| Runtime entrypoint | 72/259 识别到 `scripts/core.py` 或 `scripts/run.py` | 72 个入口 100% 带 typed contract + 显式策略；其余 187 个为摘要型资产 |
| Structured discovery | structured triggers 168/259，negative triggers 184/259 | route-bench `hit@1=0.9581` 依赖 `expert_scoped_filter`，`raw_global=0.9033` 低于 0.94 门禁；8 条 workflow-* 用例数 0（按 D-P3 声明不可路由并机读排除） |
| Typed contract | 74/259（其中 72 个可执行入口全量覆盖） | 四个 VOC Candidate 已声明；其余仍只有摘要或未分类 |
| Execution policy | risk 74/259，显式 side effects 72/259，完整 policy 74/259 | S5 自证器已覆盖全部 72 个 executable 入口；`skill_runner.py` 在派发前强制 registry policy，但负向授权测试未按职责槽覆盖 |
| Quality evidence | manifest 一致 237/259；有自动化测试 75/259；有 eval report 23/259 | VOC 四家族字段级执行报告仍是最集中的实证；双臂/盲评真实样本未补齐 |
| Relationships | unresolved 0/259 | `marketingskills` 与 `file-history` 历史引用通过显式 alias 规范化并保留记录 |

以上是静态与本地验证事实，不是 Agent 线上触发率、任务成功率或生产安全性的证明。所有读数对外一律附「自测级 · 证据上限 M2 · 未经独立验收」；S/L 级不等于 M 级。

## 控制面数据流

```mermaid
flowchart LR
    A[skills/*/SKILL.md<br/>identity + explicit declarations] --> D[sync_runtime_registry.py]
    B[skills_structure.csv<br/>business classification] --> D
    B --> E[sync_master_index.py]
    C[raw node / edge / route sources] --> F[sync_graph_runtime_maps.py]
    K[discovery_contexts.yaml<br/>interaction policy] --> L[ContextualRoutingService]
    F --> G[normalized graph CSV]
    G --> D
    D --> H[skill_runtime_registry.yaml]
    E --> I[validate_graph_consistency.py]
    K --> I
    G --> I
    H --> I
    H --> L
    L --> M[GET /api/chat/route-intent<br/>Candidate discovery only]
    I --> J[Future Agent planner / executor]
```

Runtime Registry 是生成的投影视图，不替代 `SKILL.md`、`skills_structure.csv` 与 raw graph sources。这样可避免出现多个可写“真相源”。

## 面向 Agent 的四层能力

| 层 | 需要解决的问题 | 当前状态 | 激活门禁 |
|---|---|---|---|
| Discovery | 何时触发、何时不触发、搜索召回 | 双层 context policy 已接入 evaluator/API/UI；raw lexical 仍保留作对照 | 扩充真实任务集 + expected/forbidden 人工标注 + 业务阈值 |
| Planning | 单 Skill 还是组合、顺序与依赖是什么 | 84 条 curated edges、17 条 route rows（4 个命名 route） | 不自动生成依赖边；新增边必须有来源和业务解释 |
| Execution | 输入输出、工具权限、副作用、审批 | VOC Candidate 字段级 fixture conformance 与 execution report 覆盖 4/4；四 Skill/四样本计划已批准，但当前真实输入仅 1/4，Provider/prompt/rubric 未批准，双臂执行为 0 | Runtime 强制 + 负向授权测试 + 经批准的 paired real-task baseline |
| Evaluation | 是否真正提高成功率和业务结果 | 静态资产覆盖可见，业务结果未测 | shadow/backtest 证据 + 人工验收 + 业务 KPI |

## 核心决策原则

1. **Registry 是编译产物，不是第二套手工主数据。** 身份、声明、分类与图谱分别回到各自权威源修改。
2. **未知不等于允许。** 缺失值固定落为 `unclassified`、`unknown`、空工具白名单或 `null` 审批状态。
3. **Catalog、Candidate、Activated 分层。** 进入搜索候选不代表允许自动执行；Activated 必须通过 contract 和 policy 门禁。
4. **Graph edge 只接受人工维护或可追溯来源。** 节点补齐可以机械执行，依赖关系不能从命名或文本相似度推断。
5. **先测触发，再扩规模。** 不以 Skill 数量增长替代 recall、误触发、任务成功率与业务价值证据。
6. **阈值由误触发成本决定。** benchmark 已预留指标，但在真实任务和业务损失模型确认前不设置伪精确目标。

## 执行状态与 To-do（S0-S6）

S0-S6 是项目内部评估模型，不是行业正式标准。当前可复现结果如下；具体 blocker、验收条件、依赖顺序和逐项 TODO 以 [`skill-graph-s0-s6-assessment.md`](skill-graph-s0-s6-assessment.md) 为单一记录。

| Scale | 当前状态 | 当前结论 |
|---|---|---|
| S0 Catalog Integrity | `meets_local_gate` | Registry/graph 本地完整性闭合；7 个节点仍待人工语义归图 |
| S1 Trigger & Search | `partial` | 1 个 reviewed real case：raw Recall@5=0.00，context Recall@5=1.00、forbidden-any-hit=0.00；5 个 L2 fixture 已通过；阈值未定 |
| S2 Execution Quality | `blocked` | L2 fixture 为 0.00/1.00；四 Skill/四样本计划已批准，CBEC 已选择 Momcozy 吸奶器并锁定 Elvie、Willow、Medela 竞品范围；匹配政策、单主机/Hub + 软管 + 双侧集奶杯产品形态、美国市场基础双边套装税前品牌标价/MSRP USD 190–280 价格带，以及四个代表型号已批准；三类来源、隐私/溯源约束及 4×3×10=120 定性配额已批准。24-entry allowlist 仍为 `approved/partial/partial_no_go`；Pumping Essentials 已替换 Willow 官网并获批为 metadata-only Backup；9-profile 官方政策 review 为 `completed/verified_no_go`，Agent 可执行 route 0。`platform_specific_multi_route` 已获 strategy-only 批准，`acquisition_route_decisions_ready=true`；三份 packet 已本地准备并 digest 锁定，请求方 content-only 复核已通过，YouTube 主体类型已确认成 `organization`、申请国家或地区已确认成 `美国`，`youtube_applicant_entity_type_confirmations_ready=true`、`youtube_applicant_country_or_region_confirmations_ready=true`，但组织名称及正式业务/法务/采购与外部提交仍未批准；尚未采集 CBEC 真实输入；1 个 reviewed real input 仍只覆盖单帖 Skill；Provider/prompt/验收标准未批准，paired arms 0/2、人工评审 0/1 |
| S3 Efficiency | `partial` | 有时延/token 字段，没有 pilot 聚合效率证据 |
| S4 Composition | `blocked` | 1 个试点 Skill 未归图，正式 VOC route 0 |
| S5 Governance | `blocked` | 完整显式 policy 4/4；discovery Registry consumer 1，execution enforcer 0 |
| S6 Business Reuse | `not_evaluated` | 没有可归因业务结果数据 |

已执行：新增 `evaluate_skill_graph_scales.py`、policy provenance、真实/fixture 来源隔离、双层 discovery context policy、四个 VOC Candidate 的 typed contract/显式 policy、13 个 contract tests、字段级 schema validator、四份 digest 锁定的 L2 execution report、fixture 对照、真实任务 paired review manifest/validator、四 Skill/四样本采样计划确认、24-entry 元数据 inventory/条件式 allowlist、9-profile 官方政策/Willow Backup benchmark，采用 Pumping Essentials 作为 metadata-only Backup，确认 `platform_specific_multi_route` 的 strategy-only 路线选择与顺序，完成 YouTube/Reddit/电商三份 local prepare-only packet 与 digest-locked receipt，并记录请求方 content-only 复核通过。未执行：正式业务/法务/采购批准、组织/owner/官方提交入口补齐、取得平台书面许可或合规 API route、提交外部申请、账号/API Project 或凭证动作、connector 实现、评论正文采样、补齐另外 3 条 reviewed real input、Provider 双臂调用、业务 prompt/rubric 阈值批准、盲评、字段级 Runtime dispatch enforcement、激活、真实发送、部署或 production mutation。

### VOC pilot 路由边界

| Candidate Skill | 当前 graph | 应命中 | 不应命中 |
|---|---|---|---|
| `cbec-customer-voice-analyzer` | `CBEC_SKILLS` | 跨平台用户声音、竞品对比与购买决策旅程重建 | 仅做单平台批量评价统计 |
| `da-voc-sentiment-analyzer` | `CBEC_CROSS_BORDER` | 批量产品评价的情感、痛点、卖点与改品分析 | 少量单帖、实时舆情或跨平台决策旅程 |
| `voc-single-post-intelligence-mining` | `CATALOG_UNASSIGNED` | 单帖、单页、单个评论串的深度证据与反直觉洞察 | 全网批量爬取或长周期监测 |
| `da-social-sentiment-tracker` | `CBEC_CROSS_BORDER` | 有品牌词、社媒数据源和时间范围的长期舆情跟踪 | 纯站内评价分析或没有社媒数据源 |

`voc-skills-bundle/` 中的 bundle-only Skill 不在正式 Runtime Registry 内，本 benchmark 不将其当作可路由节点。该目录仍是独立便携快照，本轮未同步四个正式 Candidate 新增的候选触发声明，因此不能把它当作正式 Skill 的最新镜像。`voc-single-post-intelligence-mining` 可参与 discovery 评测，但在人工确认 graph membership 前不得进入 Activated workflow。

## 当前不确定项与需要的业务决策

- 首批 workflow 已确认为 `voc-comment-analysis`；已有 1 个脱敏真实请求和人工路由标注，但它不足以代表完整业务分布。
- 5 个 digest 锁定的 repository fixtures 已用于本地诊断；真实正例/反例/歧义例、误触发代价和 acceptable top-k 仍未形成完整集合。
- content-only 产品规则已确认并落地：选择 `voc-comment-analysis` 后默认按单评论分析；通用对话没有显式任务动作时先澄清。该规则仍需更多真实问句、混合语言和歧义样本验证。
- `CATALOG_UNASSIGNED` 中 7 个节点尚未取得人工确认的 graph membership；同步器不会从名字或业务域猜测。
- 四个 Candidate 已按当前代码能力声明副作用：本地纯分析无需审批，LLM/provider 与社媒 API 需要审批；`restricted` 的具体授权范围、有效期与审计字段尚未确认。
- S2 review manifest 已锁定现有用户脱敏评论、active discovery benchmark 与单帖 Skill digest；四 Skill/四样本计划已经用户确认。CBEC 的品牌/竞品、形态、价格带、代表型号、三类来源和 4×3×10=120 定性配额均已锁定；不得推断统计代表性、市场占比或问题发生率。24-entry inventory/条件式 allowlist 为 `approved/partial/partial_no_go`，其中 Pumping Essentials metadata-only Willow Backup 已批准；政策 artifact 以 digest 锁定 9 个 profile，结果为 `completed/verified_no_go`；YouTube/Reddit/电商平台分治的路线选择与顺序已获 strategy-only 批准，三份 packet 已按 local prepare-only 生成并通过请求方 content-only 复核；YouTube 主体类型已按 L1 用户确认记录为 `organization`、申请国家或地区为 `美国`，组织名称仍未记录。validator 显示 `acquisition_route_decisions_ready=true`、`authorization_packet_preparations_ready=true`、`authorization_packet_content_approvals_ready=true`、`youtube_applicant_entity_type_confirmations_ready=true`、`youtube_applicant_country_or_region_confirmations_ready=true`，同时保留 `platform_source_availability_incomplete` 与 `platform_policy_boundary_no_go`，并拒绝 raw body、身份字段、artifact/packet digest 漂移、Agent 执行越权、metadata-only/strategy-only 权限扩张、主体类型或国家/地区字段向组织身份核验扩张、content-only 向正式审批扩张和外部提交假声明。以上证据都没有生成真实样本；当前仍为 1/4 Pilot Skill，缺 3 条 reviewed real input，Provider/model/call/token scope、共同 prompt 和每个 rubric pass rule 均未获业务批准。
- 当前只有 Candidate discovery 消费 Runtime Registry；没有 execution path 强制 Registry policy，也没有 production Agent 运行证据。

## 本地门禁

```bash
python3 layout/scripts/sync_graph_runtime_maps.py --check
python3 layout/scripts/sync_runtime_registry.py --check
python3 layout/scripts/validate_graph_consistency.py
python3 layout/scripts/evaluate_skill_discovery.py --validate
python3 layout/scripts/evaluate_skill_discovery.py \
  --benchmark layout/benchmarks/voc-comment-analysis-fixtures.yaml \
  --validate
python3 layout/scripts/evaluate_skill_graph_scales.py --require-s0
python3 layout/scripts/evaluate_voc_execution_quality.py --check
python3 layout/scripts/validate_voc_execution_review.py --check
python3 -m unittest skills._shared.test_json_schema_validator -v
python3 -m unittest discover -s skills/cbec-customer-voice-analyzer/tests -p 'test_contract.py' -v
python3 -m unittest discover -s skills/da-voc-sentiment-analyzer/tests -p 'test_contract.py' -v
python3 -m unittest discover -s skills/voc-single-post-intelligence-mining/tests -p 'test_contract.py' -v
python3 -m unittest discover -s skills/da-social-sentiment-tracker/tests -p 'test_contract.py' -v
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
