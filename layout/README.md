---
title: Skills 结构化管理说明
doc_type: workflow
module: skills-governance
topic: layout-management
status: stable
created: 2026-05-31
updated: 2026-08-22
owner: self
source: human+ai
---

# Skills 结构化管理说明（layout）

本文档说明 Skill inventory、Runtime Registry、graph CSV 的权威边界、同步流程和维护规范。

## 当前基线（已同步）

- Skills 总数：**81**
- 数据来源：`skills/*/SKILL.md`（由 `layout/scripts/sync_skills.py` 解析）
- 最近同步目标文件：`layout/skills_structure.csv`
- Runtime Registry：**81** 个 Skill；**72** 个识别到 `scripts/core.py` 或 `scripts/run.py` 入口
- 当前声明覆盖：结构化 triggers **4**、negative triggers **4**、typed contracts **4**、已分类 risk **4**、完整 runtime policy **4**
- 当前质量证据：有自动化测试 **12/81**、eval report **21/81**；四个 VOC Candidate 的 deterministic contract tests、字段级 schema 校验和 current execution report 均覆盖 **4/4**
- Graph membership：**7** 个无显式归属的 Skill 隔离在 `CATALOG_UNASSIGNED`，等待人工归图
- Discovery pilot：已确认 `voc-comment-analysis`，4 个正式 Registry Skill 仅进入 Candidate scope；双层 context policy 对 1 个 reviewed real case 的 Recall@5 为 **1.00**、forbidden-any-hit@5 为 **0.00**，raw lexical 对照 Recall@5 仍为 **0.00**；5 个 repository fixtures 仅为 L2 诊断
- S2 reviewed execution intake：四 Skill/四样本计划已获用户确认；`cbec-customer-voice-analyzer` 的 Momcozy 吸奶器跨平台竞品旅程已登记为 **LO-S 合成任务模板**，品牌、形态、价格带、四个代表型号、三类来源与 4×3×10=120 定性配额均已锁定。24-entry 条件式 allowlist 为 **approved/partial/partial_no_go**；Pumping Essentials 已替换 Willow 官网并获批为 metadata-only Willow Backup；9-profile 官方政策 review 为 **completed/verified_no_go**，当前 Agent 可执行 route 为 0。YouTube 官方 API、Reddit 商业许可与电商逐来源权利核验的 **platform-specific multi-route** 已获 strategy-only 批准，`acquisition_route_decisions_ready=true`；三份 authorization packet 已按 **local prepare-only** 生成并由 receipt 锁定，`authorization_packet_preparations_ready=true`。请求方 content-only 复核已通过，YouTube 主体类型已确认成 `organization`、申请国家或地区已确认成 `美国`，`youtube_applicant_entity_type_confirmations_ready=true`、`youtube_applicant_country_or_region_confirmations_ready=true`；组织名称、正式业务/法务/采购或平台批准仍缺失。三份仍未提交，也没有授权账号/API Project、凭证、connector 或正文。过滤后配额、平台许可/合规 API、sampling protocol 均未闭合；真实输入仍只覆盖 **1/4** Pilot Skill，Provider、prompt contract 和验收 rubric 未批准，paired arms **0/2**、盲评 **0/1**
- S0-S6 assessment：S0 达到本地门禁；S1/S3 部分具备；S6 未评估；S2/S4/S5 阻断

上述 4 个 contract/policy 均属于 `voc-comment-analysis` Candidate；其余未分类项继续 fail-closed。四个 Candidate 已通过当前受支持 JSON Schema 子集的字段级 fixture conformance，并建立 no-Skill pass-through/single-Skill 结构对照；未知 schema 关键字会 fail-closed。真实任务 review manifest 只证明输入和待决策项已登记，不证明 Provider 执行或业务增益。

## 统计快照

### 1) 业务领域分布

| 业务领域 | 数量 |
|---|---:|
| 跨境电商 | 64 |
| Skill管理 | 5 |
| 知识工程 | 5 |
| 开发工具 | 3 |
| 文档处理 | 2 |
| 数据分析 | 1 |
| 数据洞察 | 1 |

### 2) 复杂度分布

| complexity | 数量 |
|---|---:|
| standard | 40 |
| complex | 37 |
| minimal | 4 |

### 3) 技术类型 Top（按数量）

| tech_type | 数量 |
|---|---:|
| Marketing | 9 |
| Analyzer | 5 |
| Orchestrator | 5 |
| SalesOperations | 5 |
| BusinessAnalytics | 4 |
| BrandMarketing | 3 |
| DataAnalytics | 3 |
| ProductPlanning | 3 |
| GTMPromotion | 2 |
| MarketReport | 2 |
| MarketResearch | 2 |
| Parser | 2 |
| SkillManagement | 2 |
| TechnicalDoc | 2 |
| TrendAnalysis | 2 |
| Utility | 2 |

### 4) Skill 命名前缀分布

| 前缀 | 数量 |
|---|---:|
| `cbec-` / `cbec` | 15 |
| `mkt-` / `mkt` | 10 |
| `ecom-` / `ecom` | 7 |
| `kee-` / `kee` | 7 |
| `lute-` / `lute` | 6 |
| `seo-` / `seo` | 6 |
| `scm-` / `scm` | 5 |
| `so-` / `so` | 5 |
| `da-` / `da` | 5 |
| `bm-` / `bm` | 3 |
| `gtm-` / `gtm` | 3 |
| `pp-` / `pp` | 3 |
| `com-` / `com` | 1 |
| `company-` / `company` | 1 |
| `cross-` / `cross` | 1 |
| `data-` / `data` | 1 |
| `file-` / `file` | 1 |
| `voc-` / `voc` | 1 |

## 文件结构

```text
layout/
├── benchmarks/              # 发现/执行 benchmark 与来源可用性 inventory（真实样本、fixture、元数据分层）
├── graph-testing/            # 图谱 CSV、跨链路测试产物和阶段报告
├── discovery_contexts.yaml  # 通用/所选工作流的 content-only 路由策略
├── skills_structure.csv      # Skills 结构化总表（主数据）
├── skills_master_index.yaml  # 图谱主索引（code -> skill_dir -> capability）
├── skill_runtime_registry.yaml # 生成的运行时 Registry；禁止手改
├── routing_rules.yaml        # 路由规则配置
├── ke_config.yaml            # 知识工程配置
├── README.md                 # 本文档
└── scripts/
    ├── sync_skills.py        # 自动同步 CSV
    ├── sync_master_index.py  # 从 CSV 生成全量 master index
    ├── sync_graph_runtime_maps.py # 归一化 node/edge/route CSV
    ├── sync_runtime_registry.py # 生成 fail-closed Runtime Registry
    ├── evaluate_skill_discovery.py # 触发/搜索 benchmark baseline
    ├── evaluate_voc_execution_quality.py # VOC L2 执行 fixture 与报告生成/校验
    ├── validate_voc_execution_review.py # 真实任务双臂评审清单与证据门禁
    ├── evaluate_skill_graph_scales.py # 只读 S0-S6 证据评估
    ├── validate_graph_consistency.py # 统一一致性校验
    └── tests/                # Registry/graph 回归测试
```

## 权威来源与生成边界

| 信息 | 权威来源 | 生成/消费产物 |
|---|---|---|
| identity、version、description、显式 runtime 声明 | `skills/*/SKILL.md` | `skill_runtime_registry.yaml` |
| 业务分类与输入输出摘要 | `skills_structure.csv` | master index、Runtime Registry |
| graph membership | `graph-node-map.csv` | graph API/校验器 |
| dependency edge | `graph-edge-map.csv` | `graph-edge-map-normalized.csv` |
| route | `graph-route-map.csv`、`routing_rules.yaml` | graph/路由消费端 |
| interaction context、content-only action、Candidate signals | `discovery_contexts.yaml` | discovery evaluator、`GET /api/chat/route-intent` |
| VOC execution fixture 与 assertions | `benchmarks/voc-execution-quality-fixtures.yaml` | 四份生成式 execution report、S2 assessment |
| VOC reviewed execution intake | `benchmarks/voc-execution-quality-review.yaml` | Provider/阈值/样本/双臂/人工评审 fail-closed 状态 |
| CBEC 平台来源元数据 inventory | `benchmarks/voc-cbec-platform-source-availability-20260822.yaml` | 24 个 Primary/Backup 入口、metadata-only Willow Backup 采用记录与 S2 blocker；不含评论正文 |
| CBEC 平台政策边界 benchmark | `benchmarks/voc-cbec-platform-policy-boundaries-20260822.yaml` | 9-profile Terms/robots/API 矩阵、Willow Backup 证据与 `verified_no_go`；不含评论正文 |
| CBEC 授权路线决策 benchmark | `benchmarks/voc-cbec-acquisition-route-decision-20260822.yaml` | metadata-only Willow Backup 与 YouTube/Reddit/电商平台分治 strategy-only 决策已批准；无外部提交或执行授权 |
| CBEC authorization packet preparation receipt | `benchmarks/voc-cbec-authorization-packet-preparation-20260822.yaml` | 锁定三份本地草案 digest；YouTube 主体类型已确认为 `organization`，名称/国家未记录，未提交、无外部执行授权 |
| CBEC authorization packet 草案 | `../docs/architecture/voc-cbec-authorization-packets/` | 三份 `draft / approved_content_only_by_requesting_user / not_submitted` Markdown；不含凭证或评论正文 |

`skill_runtime_registry.yaml` 与 `graph-edge-map-normalized.csv` 是生成物。缺失的风险、权限、副作用、网络与 typed contract 必须保留为 `unclassified` / `unknown` / 空权限，不得从自然语言猜测成“允许”。Registry 的 `runtime.declaration_sources` 同时记录每个 policy 值来自显式声明还是 `default_fail_closed`。

`discovery_contexts.yaml` 是发现策略，不是执行授权：它可以在已选择 `voc-comment-analysis` 时选择 Candidate，或在通用模式要求澄清，但不能把 Candidate 提升为 Activated，也不能绕过 Runtime Registry contract/policy。

`graph-node-map.csv` 中的 `source_file` 不是自由备注：只允许 catalog、五份明确 graph 文档或 raw edge map。catalog 来源的 graph 会按显式 master/override 重算；文档来源必须在对应 graph 中完整列出 Skill；edge 来源必须有同 graph endpoint 证据。未知、拼写错误或无证据来源直接阻断同步。

## `skills_structure.csv` 字段定义（14列）

| 字段 | 说明 |
|---|---|
| `business_domain` | 业务域（如跨境电商、知识工程、Skill管理等） |
| `tech_type` | 技术类型（如 Analyzer、Orchestrator、SEO 等） |
| `name` | skill 名称（应与目录名一致） |
| `description` | 技能简介（通常来自 SKILL frontmatter） |
| `core_function` | 核心功能摘要 |
| `input` | 关键输入 |
| `output` | 关键输出 |
| `use_cases` | 典型使用场景 |
| `related_skills` | 关联技能 |
| `ecommerce_scenarios` | 跨境电商映射场景 |
| `complexity` | `minimal` / `standard` / `complex` |
| `dependencies` | 依赖信息 |
| `compatibility` | 模型兼容性 |
| `quick_tip` | 快速调用建议 |

## 同步流程（增量）

1. 运行同步脚本（从 `skills/` 增量更新到 `layout/skills_structure.csv`）：

```bash
cd layout
python3 scripts/sync_skills.py
```

2. 同步全量 master index：

```bash
python3 scripts/sync_master_index.py
```

3. 归一化 runtime graph maps：

```bash
python3 scripts/sync_graph_runtime_maps.py
```

4. 重新生成 Runtime Registry：

```bash
python3 scripts/sync_runtime_registry.py
```

5. 人工校验重点字段：
   - `business_domain`
   - `tech_type`
   - `ecommerce_scenarios`
   - `quick_tip`

6. 如有目录重命名（例如 skill 改名），同步检查并更新：
   - `layout/skills_master_index.yaml`
   - `layout/routing_rules.yaml`（若有引用）

7. 执行完整本地门禁：

```bash
python3 scripts/sync_graph_runtime_maps.py --check
python3 scripts/sync_runtime_registry.py --check
python3 scripts/validate_graph_consistency.py
python3 scripts/evaluate_skill_discovery.py --validate
python3 scripts/evaluate_skill_discovery.py \
  --benchmark layout/benchmarks/voc-comment-analysis-fixtures.yaml \
  --validate
python3 scripts/evaluate_skill_graph_scales.py --require-s0
python3 scripts/evaluate_voc_execution_quality.py --check
python3 scripts/validate_voc_execution_review.py --check
PYTHONPATH=.. python3 -m unittest skills._shared.test_json_schema_validator -v
PYTHONPATH=.. python3 -m unittest discover -s ../skills/cbec-customer-voice-analyzer/tests -p 'test_contract.py' -v
PYTHONPATH=.. python3 -m unittest discover -s ../skills/da-voc-sentiment-analyzer/tests -p 'test_contract.py' -v
PYTHONPATH=.. python3 -m unittest discover -s ../skills/voc-single-post-intelligence-mining/tests -p 'test_contract.py' -v
PYTHONPATH=.. python3 -m unittest discover -s ../skills/da-social-sentiment-tracker/tests -p 'test_contract.py' -v
python3 -m unittest discover -s scripts/tests -p 'test_*.py' -v
PYTHONPATH=.. npx --yes pyright@1.1.411 \
  scripts/sync_graph_runtime_maps.py \
  scripts/sync_runtime_registry.py \
  scripts/evaluate_skill_discovery.py \
  scripts/evaluate_voc_execution_quality.py \
  scripts/validate_voc_execution_review.py \
  scripts/evaluate_skill_graph_scales.py \
  scripts/validate_graph_consistency.py \
  scripts/tests/test_runtime_governance.py
```

8. 回归检查重点：
   - 确认 `name` 与 `skills/<dir>` 一致
   - 不存在失效目录引用
   - CSV 不含 `[TODO]`（生产态建议）
   - `python3 scripts/validate_graph_consistency.py` 通过

## 常见问题

- **Q: 为什么 CSV 里会出现格式噪声（如代码块片段）？**
  - A: `sync_skills.py` 会从 `SKILL.md` 自动抽取字段，某些技能文档结构较长时可能带入片段。建议按需人工精修。

- **Q: 同步会覆盖人工字段吗？**
  - A: 脚本设计为保留已填写的关键人工字段；建议先提交后再同步，避免误操作。

- **Q: README 是否每次都要手工改？**
  - A: 建议在“技能规模/结构变化明显”后更新本文件统计快照。

## 维护建议

- 每次 skills 大批量变更后执行一次同步。
- 每周做一次 `layout` 引用校验（尤其是 `skills_master_index.yaml` 路径）。
- CI 已执行 inventory dry-run、graph/Registry checks、统一 validator、四个 VOC contract tests、字段级 schema validator、execution report freshness、治理回归测试和固定版本 Pyright；新增治理脚本时同步更新该白名单。
