# sage_workflow

## English Summary

`sage_workflow` is an independent engineering repository for AI Agent Skills, Store `workflow_pack.v1` deliverables, Xpert evidence assets, and the Skill lifecycle workbench. It is the candidate capability supply backend for Sage standard workflows (production, self-check, mapping, evidence trails); runtime execution, AccessPlan issuance and publishing remain with Store/host. Semantic authority lives in `Sage-Native-soul/docs/contracts/`. All outputs are self-tested only (evidence ceiling M2, no independent acceptance); S/L grades are not M grades.

It operates as a **strictly orthogonal dual-track supply factory** pinned to **Contract Epoch 1.6 (`51/51`)**:

- **Track A (`skills/`, Sanbao Official Skill Market V2)**: `259` active catalog skills (`251` regular + `8` generated `skills/workflow-*` orchestration manuals rendered from `presets/workflows.json`), `72` canonical `core.py`/`run.py` executable entrypoints with S5 contract tests (`74` typed contracts, `262` node rows, `184` quarantined, `84` normalized edges, `17` route rows, `23` eval reports; self-tested candidate supply layer, not registered). Compiled via `scripts/compile_sanbao_market.py` into `src/backend/app/data/market_catalog.json` (`10` categories, `catalog_sha256: 4fce724eca2f`, `<=60K` self-contained `SKILL.md`, `<=16` UTF-8 bundle files, zero legacy host leaks).
- **Track B (`workflows_store/`, Store `workflow_pack.v1` Orthogonal Compiler Factory, live in `Sage-2.0` production)**: strictly decoupled from `skills/`, `presets/workflows.json`, `layout/`, and `market_catalog.json` (zero count pollution). Ships `48/48` data-driven flagship Store workflow packs (`ST-901..ST-948`, `v1.0.0`, `asset_kind: "workflow"`, `engine_interface_version: "mcp-v1"`, `permission_tier: "read_only"`), each a 5-file declarative cleanroom bundle (`meta.json`, `workflow_ir.json`, `input.schema.json`, `output.schema.json`, `view_template.json`) compiled into `workflows_store/_dist/<slug>/` + `workflows_store/_dist/manifest.json` (`workflow_pack.dist_manifest.v1`, `pack_count: 48`). Repo-only `golden_eval/` (`4` cases/pack = `192` deterministic GT `Δ=0.00` regression fixtures) is physically stripped from `_dist/` and verified by V1–V5 fail-closed gates (`scripts/verify_store_workflow_pack.py --all --check-dist`). Public non-exam trial samples for Wave 5–6 (`16` packs) are exported separately to `workflows_store/_dist_samples/<slug>.json` (never entering `_dist/`).
- **Contract Epoch 1.6 (`51/51`) & Single `D04-05` Mirror (`24` Rules)**: `contracts-pin.json` (`sage-contracts-pin-v1.1`, `contract_epoch: "1.6"`, `soul_commit: "6d143275f0110a0e594a4a0ddd97cc108a92577a"`) pins `51/51` contracts from `Sage-Native-soul/docs/contracts/` (consumer read-only mirror verified by `scripts/check_soul_contracts_pin.py`, which explicitly `SKIP`s with exit `0` when `SAGE_SOUL_ROOT` is absent). `layout/soul_seller_sanitization_rules.v1.json` is the single canonical mirror of the `24` `D04-05` seller sanitization rules (`sha256: 3e8ffebc1100...`), verified by `scripts/sync_seller_sanitization_rules.py --check`.
- **Lifecycle Workbench & Single-Command Fail-Closed Gate**: An incubation area in `under_review_skill/`, structured governance index in `layout/`, Universal Skill Schema specs in `docs/`, and a single-command fail-closed gate (`PYTHONDONTWRITEBYTECODE=1 python3 scripts/gate.py --full`) executing `39/39` checks (`s5 contract tests mounted: 72`).

The Skill incubation operating model is:

1. Draft and test skills in `under_review_skill/`
2. Run evaluation and optimization loops
3. Promote qualified skills into `skills/` for release

Current incubation & feed state:

- `under_review_skill/` holds 3 valid incubation packages: `lute-skills-security-validator`, `skill-forge`, `xpert-wave-runner` (`opinion-impact-level-checklist` and `crisis-statement-approval-checklist` were promoted to `skills/` on 2026-12-11).
- Official Sanbao Market V2 (`generic-skill-catalog-v1`) feed is compiled via `scripts/compile_sanbao_market.py` and served at `GET /api/market/v1/skills.json` (`<=60K` self-contained `SKILL.md`, `<=16` UTF-8 bundle files, zero legacy host leaks). Repo-side catalog compiles to 259/259 installable (251 skills + 8 generated orchestration manuals); the deployed feed still served 251/251 on 2026-12-14 (verified by read-only GET) and only reaches 259 after the next release — see T10 in `docs/plans/sanbao-delivery-v2-tickets.md`.
- Capability map & open backlog ledger: `docs/reviews/capability-map-and-backlog-20261214.md`.
- See `docs/workflows/skill-lifecycle-workflow.md` for the authoritative lifecycle process, `docs/reviews/skill-inventory-20261205.md` for the two-layer skill inventory, and `workflows_store/README.md` for the Store workflow pack compiler factory.

`sage_workflow` 是一个独立的 AI Agent Skill 与 Store 旗舰工作流包工程化仓库，包含：

- **Track A 正式技能目录（`skills/`）**：`259` 个正式可发布 Skills（含 `251` 个常规 Skill + `8` 个由 `presets/workflows.json` 生成的 `workflow-*` 编排说明书）
- **Track B Store 工作流包编译母厂（`workflows_store/`）**：`48/48` 个数据驱动旗舰 Store 工作流包（`ST-901..ST-948`，`workflow_pack.v1`），已上线 `Sage-2.0` 生产环境
- **跨仓契约锁步与单源清洗镜像**：`contracts-pin.json`（Contract Epoch 1.6，`51/51` 契约）与 `layout/soul_seller_sanitization_rules.v1.json`（`D04-05` `24` 条卖家清洗规则单源镜像）
- **预发布孵化区（`under_review_skill/`）**、**结构化治理索引（`layout/`）**与 **Universal Skill Schema 规范文档（`docs/`）**

项目目标是把“Skill 创建 -> 评估 -> 优化 -> 发布”与“Store 工作流包声明式编译 -> V1–V5 净室校验 -> `_dist/` 确定性分发”做成两条严格正交、全自动门禁（`39/39`）保护的工程闭环。

## 双轨交付架构与契约纪元（Dual-Track Architecture & Contract Epoch 1.6）

本仓采用**双轨正交交付架构**：Track A 与 Track B 物理隔离、零计数污染，共同锚定于 `Sage-Native-soul` 语义权威与 Contract Epoch 1.6 锁步机制。

| 维度 | Track A：Sanbao 官方技能市场 V2 (`skills/`) | Track B：Store 旗舰工作流包母厂 (`workflows_store/`) | 契约锁步与全仓门禁（Contract Lockstep & Gate） |
|---|---|---|---|
| **资产规模与状态** | `259` 个 active catalog skills（`251` 常规 + `8` 生成型 `workflow-*`），`72` canonical `core.py`/`run.py` 入口（含 S5 契约测试） | `48/48` 个旗舰工作流包（`ST-901..ST-948`，`v1.0.0`，`read_only`），**已上线 `Sage-2.0` 生产** | `Contract Epoch 1.6`（`51/51` 契约）+ 单源 `D04-05` `24` 条清洗规则镜像 |
| **产物形态与契约** | `src/backend/app/data/market_catalog.json`（`259/259` installable，`10` 分类，`catalog_sha256: 4fce724eca2f`，`<=60K` `SKILL.md`，`<=16` UTF-8 文件） | 5 文件声明式净室包（`meta.json` / `workflow_ir.json` / `input.schema.json` / `output.schema.json` / `view_template.json`）编译至 `workflows_store/_dist/` + `manifest.json`（`workflow_pack.dist_manifest.v1`，`pack_count: 48`） | `contracts-pin.json`（`sage-contracts-pin-v1.1`，`soul_commit: 6d143275f0110a0e594a4a0ddd97cc108a92577a`）；`layout/soul_seller_sanitization_rules.v1.json`（`sha256: 3e8ffebc1100...`） |
| **测试与隔离护栏** | `262` node rows、`184` quarantined、`84` normalized edges、`17` route rows、`74` typed contracts、`23` eval reports | 仓内 `golden_eval/`（每包 `4` 例 = `192` 组确定性 GT `Δ=0.00` 回归用例）编译时物理剥离；严格不写入 `skills/`、`presets/workflows.json`、`layout/`、`market_catalog.json` | 语义权威归属 `Sage-Native-soul/docs/contracts/`（本仓为只读消费镜像）；无兄弟 Soul 目录时显式 `SKIP`（退出码 `0`） |
| **核心编译 / 门禁脚本** | `scripts/compile_sanbao_market.py`（`--check`） | `scripts/compile_store_workflow_pack.py --all` & `scripts/verify_store_workflow_pack.py --all --check-dist`（V1–V5） | `scripts/check_soul_contracts_pin.py`、`scripts/sync_seller_sanitization_rules.py --check`、`scripts/gate.py --full`（`39/39` 项，`s5 contract tests mounted: 72`） |

## 独立化迁移

本仓库已按 `docs/migration/2026-12-07-sage-workflow-independence-migration.md` 完成独立化迁移。仓内 `xpert/` 保存 Xpert 正式答案资产，仓内 `sources/` 保存最小外部依赖快照。核心治理构建默认不依赖 `Sage_hub` 兄弟目录或 `~/project/xpert`。

## 仓库结构

```text
sage_workflow/
├── README.md
├── CLAUDE.md
├── contracts-pin.json                            # Contract Epoch 1.6（51/51 契约 SHA-256 锁步清单）
├── docs/
│   ├── repo-layout.md                            # 仓内目录权威定位与决策树
│   └── universal-skill-schema.md
├── layout/
│   ├── skills_structure.csv       # 259 skills 完整索引（259/259 I/O 契约已提取）
│   ├── soul_seller_sanitization_rules.v1.json    # D04-05 24 条卖家清洗规则唯一权威镜像
│   ├── README.md
│   └── scripts/sync_skills.py
├── workflows_store/                              # Track B：Store workflow_pack.v1 正交编译母厂
│   ├── README.md                                 # 5 文件包契约、slug 互斥锁与 CLI 说明
│   ├── _schemas/                                 # 离线 Draft 2020-12 Schema 与 852 保留 slug 互斥锁
│   ├── _shared/                                  # 离线校验、双层净室扫描、视图护栏与 GT 冒烟内核
│   ├── _dist/
│   │   ├── manifest.json                         # workflow_pack.dist_manifest.v1（pack_count: 48）
│   │   └── <slug>/                               # 物理剥离 golden_eval/ 后的 5 文件净室分发包（×48）
│   ├── _dist_samples/                            # 公开非考卷试跑样本（Wave 5–6 16 份 <slug>.json，不进入 _dist/）
│   └── <slug>/                                   # ST-901..ST-948 旗舰工作流源码包（×48，含仓内 golden_eval/）
├── skills/
│   ├── CBEC_SKILLS_GRAPH.md          # 14 个跨境电商 Skills 关系图谱
│   ├── KNOWLEDGE_ENGINEERING_GRAPH.md # 7 个知识工程 Skills 关系图谱
│   ├── LUTE_CORE_SKILL_GRAPH.md       # 3 个 LUTE Core Skills 关系图谱
│   │
│   ├── CBEC Skills
│   │   ├── cbec-ai-product-designer/
│   │   ├── cbec-amazon-listing-expert/
│   │   ├── cbec-bestseller-pattern-analyzer/
│   │   ├── cbec-category-sourcing-report/
│   │   ├── cbec-customer-voice-analyzer/
│   │   ├── cbec-etsy-seo-optimizer/
│   │   ├── cbec-logo-designer/
│   │   ├── cbec-market-insight-selector/
│   │   ├── cbec-market-viability-auditor/
│   │   ├── cbec-product-attribute-analyzer/
│   │   ├── cbec-product-data-analyzer/
│   │   ├── cbec-scenario-product-scout/
│   │   ├── cbec-tech-pack-generator/
│   │   └── cbec-trend-timing-analyzer/
│   │
│   ├── KEE Skills (7个)
│   │   ├── kee-anchor-based-text-splitter/
│   │   ├── kee-knowledge-similarity-analyzer/
│   │   ├── kee-mece-knowledge-extractor/
│   │   ├── kee-semantic-bucketer/
│   │   ├── kee-semantic-density-analyzer/
│   │   ├── kee-semantic-document-chunker/
│   │   └── kee-taxonomy-normalizer/
│   │
│   └── LUTE Core Skills
│       ├── lute-skills-creator/
│       ├── lute-skills-doctor/
│       ├── lute-skills-eval/
│       ├── lute-skills-manage/
│       ├── lute-llm-tech-research/
│       └── lute-skills-opt/
│
└── under_review_skill/
    └── README.md
```

## 关键模块

| 模块 | 路径 | 作用 |
|------|------|------|
| Skill 创建器 | `skills/lute-skills-creator/` | 创建和重构 Skill，包含模板、验证脚本、参考方法论 |
| Skill 结构医生 | `skills/lute-skills-doctor/` | 批量诊断目录、引用、占位目录和可自动修复项 |
| Skill 评估器 | `skills/lute-skills-eval/` | 基于六维度对 Skill 质量打分并生成评估输出（提示词级方法，无评分引擎） |
| Skill 优化器 | `skills/lute-skills-opt/` | 根据评估结果给出优化策略与修复路径（提示词级，人工回环，无自动修复引擎） |
| LLM 技术研究 | `skills/lute-llm-tech-research/` | 跟踪 Cursor、Claude Code、Skills、MCP 等实践变化并输出研究简报 |
| 预发布孵化区 | `under_review_skill/` | 试跑新 skill、连续迭代、沉淀真实样本 |
| 结构化索引 | `layout/` | 维护 `skills_structure.csv`，支持技能资产检索与映射 |

## 正式区 vs 孵化区

- `skills/`：正式发布区，强调规范化、可评估、可复用
- `under_review_skill/`：预发布区，强调快速试验和连续迭代

建议流程：

1. 在 `under_review_skill/` 创建和试跑新 skill
2. 连续沉淀高质量内容样本
3. 用 `lute-skills-eval` 做质量评估
4. 用 `lute-skills-opt` 做针对性优化
5. 达标后迁移到 `skills/` 正式发布

## Skill 生命周期工作台（Workbench）

本仓同时是 **Skill 全生命周期管理工作台**：创建 → 孵化 → 评估 → 迭代 → 晋升 → 退役的完整闭环。权威流程规范是 [`docs/workflows/skill-lifecycle-workflow.md`](docs/workflows/skill-lifecycle-workflow.md)（ADR-0001），配套盘点见 [`docs/reviews/skill-inventory-20261205.md`](docs/reviews/skill-inventory-20261205.md)。

**快速开始（新协作者）**：

1. `git clone` 后先读 `docs/workflows/skill-lifecycle-workflow.md` §0（分工边界）与 §1（状态机）。
2. 想沉淀新 skill：触发 `skill-forge`（`under_review_skill/skill-forge/`）做立项判定——新建 / 改进 / 只留文档 / 拒绝，四选一。
3. 判定通过后在 `under_review_skill/<name>/` 按 SKILL.md 模板规范（workflow §3）起草，跑 `validate-skill.py --strict`。
4. 按分级评估（L1 客观 eval / L2 真实任务验证 / L3 轻量人工，workflow §4）验收，过晋升门槛后迁 `skills/`。
5. 上线后坑点走 retro 回流迭代（workflow §5），skill 是活文档。

**目录导览**：

| 路径 | 用途 |
|---|---|
| `contracts-pin.json` | 跨仓契约锁步清单：Contract Epoch 1.6（`51/51` 契约 SHA-256 校验，只读消费镜像） |
| `workflows_store/` | Store 工作流包编译母厂：`48/48` 旗舰包（`ST-901..ST-948`）、离线 Schema、`_shared/`、净室 `_dist/` 与公开试跑样本 `_dist_samples/`（Wave 5–6 16 份） |
| `docs/workflows/` | 生命周期流程规范（唯一权威） |
| `docs/reviews/` | 周复盘与盘点报告 |
| `docs/adr/` | 架构决策记录（ADR-0001 = 本工作台立项） |
| `under_review_skill/` | 孵化区：试跑 + 迭代，过门槛才晋升 |
| `skills/` | 正式区：259 个 catalog skill（含 8 个 `workflow-*` 生成型编排说明书，禁手改） |
| `layout/` | 治理产物：索引 CSV、runtime registry（**禁手改，走 sync 脚本**） |
| `layout/soul_seller_sanitization_rules.v1.json` | `D04-05` 卖家侧 `24` 条清洗规则单源镜像（`sha256: 3e8ffebc1100...`，走 sync 脚本校验） |

**贡献入口**：新 skill 一律从 `under_review_skill/` 进；Store 工作流包一律在 `workflows_store/` 按 `workflow_pack.v1` 规范编译与校验；改治理规范先读 [`docs/repo-layout.md`](docs/repo-layout.md) 决策树；generated files（`layout/skill_runtime_registry.yaml` 等）只经 `layout/scripts/` 同步，不手改。

## Store 旗舰工作流包编译母厂（`workflows_store/` · 48/48 · Contract Epoch 1.6）

`workflows_store/` 是面向 `Sage-2.0` Store 生产环境的正交工作流包源码与确定性编译母厂，与 `skills/`、`presets/workflows.json`、`layout/` 及 `src/backend/app/data/market_catalog.json` 严格解耦（零计数污染）。详尽契约与目录细则见 [`workflows_store/README.md`](workflows_store/README.md) 与 [`docs/repo-layout.md`](docs/repo-layout.md)。

### 1) 5 文件声明式净室包与 `golden_eval/` 物理剥离

每个旗舰包（`v1.0.0`，`asset_kind: "workflow"`，`engine_interface_version: "mcp-v1"`，`permission_tier: "read_only"`）由严格锁定的 5 个离线 JSON 声明文件组成，外加仅存仓内的 `golden_eval/` 回归集：

- `meta.json`（`workflow_pack.v1`）：元数据、席位分离声明与其余 4 文件的规范化 SHA-256 摘要。
- `workflow_ir.json`（`workflow_ir.v1`）：6 阶段确定性流水线 `input_gate -> sanitization -> deterministic_compute -> expert_reasoning -> cleanroom_honesty_gate -> deliverable_packager`。
- `input.schema.json` / `output.schema.json`：离线 JSON Schema Draft 2020-12 契约（零远程 `$ref`）。
- `view_template.json`（`sage.deliverable_view.v1`）：8 区块封闭交付视图契约，强制挂载不可关闭的 `evidence_passport`。
- `golden_eval/`（**仅仓内保留，编译物理剥离**）：每包 `4` 组脱敏黄金回归用例，48 包合计 **`192` 组确定性 GT `Δ=0.00` 回归基准**；执行 `scripts/compile_store_workflow_pack.py` 编译至 `workflows_store/_dist/<slug>/` 与 `workflows_store/_dist/manifest.json`（`workflow_pack.dist_manifest.v1`，`pack_count: 48`）时，`golden_eval/` 及任何多余文件均被物理剥离，确保零时间戳、零宿主机路径的确定性分发产物。
- `workflows_store/_dist_samples/<slug>.json`（**Wave 5–6 公开非考卷试跑样本，共 16 份，不进入 `_dist/`**）：由 `scripts/export_store_public_samples.py` 导出并执行反泄题隔离校验（AL-1..AL-4）与 `Δ=0.00` 校验，仅供公开演示与零额度试跑。

### 2) 6 波次 48 个旗舰工作流包清单（`ST-901..ST-948`，48/48）

| 波次与领域 | 编号范围（数量） | 工作流包 Slug 清单 |
|---|---|---|
| **Wave 1 · 财务、税务与供应链**（Finance, Tax & Supply Chain） | `ST-901..ST-908`（8） | `monthly-settlement-reconciliation`, `payment-psp-reconciliation`, `sku-unit-economics-clv`, `crossborder-vat-tax-prep`, `demand-forecast-anomaly-guard`, `demand-replenishment-planner`, `inventory-aging-clearance-pnl`, `first-leg-freight-route-compare` |
| **Wave 2 · 商品、定价与客户增长**（Merchandising, Pricing & Customer Growth） | `ST-909..ST-916`（8） | `category-strategy-tam-planner`, `assortment-price-band-health`, `target-margin-pricing-simulator`, `multilingual-listing-launch-gate`, `omnichannel-rfm-clv-segmentation`, `customer-churn-winback-lift`, `reverse-rma-disposition-cost`, `multichannel-ad-budget-iroas` |
| **Wave 3 · OEM 寻源、品控与海外仓 3PL**（OEM Sourcing, Quality & Overseas 3PL） | `ST-917..ST-924`（8） | `oem-supplier-sourcing-quote-rank`, `oem-should-cost-tco-negotiation`, `incoming-qc-aql-inspection-gate`, `supplier-otif-quality-scorecard`, `overseas-3pl-zone-network-cost`, `last-mile-carrier-sla-rate-audit`, `cross-warehouse-transfer-planner`, `fba-3pl-shrinkage-claim-recovery` |
| **Wave 4 · 风控、合规与全渠道拓展**（Risk, Compliance & Omnichannel Expansion） | `ST-925..ST-932`（8） | `store-account-health-poa-audit`, `brand-ip-contract-dispute-audit`, `product-safety-batch-recall-gate`, `order-chargeback-fraud-risk-gate`, `omnichannel-expansion-pnl-model`, `b2b-ka-retail-rebate-quote-desk`, `creator-affiliate-roi-commission`, `integrated-campaign-budget-iroas` |
| **Wave 5 · 产研门禁、跨境合规与直播大促**（R&D Gate, Trade Compliance, Live & Promo） | `ST-933..ST-940`（8） | `product-prd-acceptance-gate`, `search-ranking-drift-bias-audit`, `listing-claim-compliance-gate`, `customs-hs-origin-duty-gate`, `livestream-conversion-risk-audit`, `mega-promo-war-room-margin-pnl`, `member-tier-perks-cost-roi`, `pdp-video-cro-funnel-experiment` |
| **Wave 6 · 跨国财资内控与客户运营**（Treasury, Internal Control & Customer Ops） | `ST-941..ST-948`（8） | `annual-budget-rolling-forecast`, `fx-hedge-exposure-landed-cost`, `group-kpi-variance-correction`, `retail-internal-control-audit`, `presale-advisory-routing-guard`, `multilingual-complaint-sla-audit`, `pr-media-sentiment-fact-audit`, `retail-data-quality-lineage-gate` |

### 3) V1–V5 Fail-Closed 五重验收门禁（`scripts/verify_store_workflow_pack.py --all --check-dist`）

- **V1（`D04-05` 卖家侧净室扫描）**：加载单源镜像 `layout/soul_seller_sanitization_rules.v1.json`（`24` 条规则），先通过 `15` 条干净样本 / `24` 条阻断样本自检，再对全量包 JSON 执行全键全值扫描。
- **V2（跨境净室 `R01–R10` 与 `_dist/` 卫生一致）**：执行跨境净室 `R01–R10` 扫描，并校验 `workflows_store/_dist/` 仅含 5 文件与逐字节 SHA-256 等价性（`golden_eval/` 严格剥离）。
- **V3（离线 Schema、Slug 互斥锁、席位分离与锁定算子）**：校验离线 Draft 2020-12 Schema；校验全局 slug 互斥锁（`workflows_store/_schemas/store_852_reserved_slugs.json` + 本地 `skills/` + `presets/workflows.json`）；校验主责/复核席位分离（`seat_id != reviewer_seat_id`，限定在 `AGT-001..AGT-050`）以及 4 个锁定确定性计算器。
- **V4（交付视图指针可达性）**：校验 `sage.deliverable_view.v1` 所有 RFC 6901 JSON Pointer 在 `output.schema.json` 中可达且 `evidence_passport` 不可关闭。
- **V5（离线 GT 数学回归）**：执行全部 `192` 组离线黄金用例冒烟计算，断言与预期结果数学误差严格满足 `Δ=0.00`。

### 4) Contract Epoch 1.6（51/51）与单源 `D04-05` 规则镜像

- **契约锁步（`contracts-pin.json`）**：采用 `sage-contracts-pin-v1.1` 格式，将 `contract_epoch: "1.6"` 下来自 `Sage-Native-soul/docs/contracts/` 的 `51/51` 契约文件锁定至 `soul_commit: "6d143275f0110a0e594a4a0ddd97cc108a92577a"`。本仓仅作为只读消费方镜像，语义权威始终归属 `Sage-Native-soul`。由 `scripts/check_soul_contracts_pin.py` 执行校验：存在兄弟 Soul 仓时逐一校验 `51/51` SHA-256；当 `SAGE_SOUL_ROOT` 不存在（例如独立 CI 环境）时显式打印 `SKIP` 并以退出码 `0` 放行。
- **单源 `D04-05` 镜像（`layout/soul_seller_sanitization_rules.v1.json`）**：统一托管 `24` 条卖家清洗规则（`sha256: 3e8ffebc1100...`），由 `scripts/sync_seller_sanitization_rules.py --check` 对照 `contracts-pin.json` 做 fail-closed 校验。

## 当前孵化状态

`under_review_skill/` 当前 3 个有效孵化包：

- `skill-forge`：生命周期流程守门员（meta-skill），L3 轻量人工评估
- `xpert-wave-runner`：xpert 答案包波次编排器，L2 真实任务验证级
- `lute-skills-security-validator`：存量安全审计孵化条目

（`opinion-impact-level-checklist`、`crisis-statement-approval-checklist` 已于 2026-12-11 晋升 `skills/` 正式区，见 `eval/reports/2026-12-11-checklist-promotion-evals.md`。）

`skills/lute-llm-tech-research/` 已在正式区运行每日 LLM 技术研究简报。

## 一键全仓门禁与市场编译

```bash
# 编译并校验 Sanbao 官方技能市场目录（259/259 合规）
PYTHONDONTWRITEBYTECODE=1 python3 scripts/compile_sanbao_market.py
PYTHONDONTWRITEBYTECODE=1 python3 scripts/compile_sanbao_market.py --check

# 编译、等价性比对并 V1–V5 校验 48/48 Store 旗舰工作流包（workflows_store/）
PYTHONDONTWRITEBYTECODE=1 PYTHONPATH=. src/backend/.venv/bin/python scripts/compile_store_workflow_pack.py --all
PYTHONDONTWRITEBYTECODE=1 PYTHONPATH=. src/backend/.venv/bin/python scripts/compile_store_workflow_pack.py \
  --slug monthly-settlement-reconciliation --out-dir workflows_store/_dist
PYTHONDONTWRITEBYTECODE=1 PYTHONPATH=. src/backend/.venv/bin/python scripts/compile_store_workflow_pack.py --all --check
PYTHONDONTWRITEBYTECODE=1 PYTHONPATH=. src/backend/.venv/bin/python scripts/verify_store_workflow_pack.py --all --check-dist

# 跨仓契约锁步（Epoch 1.6 51/51）、D04-05 单源规则镜像与文档规模一致性校验
PYTHONDONTWRITEBYTECODE=1 python3 scripts/check_soul_contracts_pin.py
PYTHONDONTWRITEBYTECODE=1 python3 scripts/sync_seller_sanitization_rules.py --check
PYTHONDONTWRITEBYTECODE=1 python3 scripts/sync_docs_scale.py --check

# 运行全仓 Fail-Closed 门禁（39/39 检查项，s5 contract tests mounted: 72）
# Mode A：独立/CI 模式（无兄弟 Sage-Native-soul 目录，pin 校验显式 SKIP 并退出 0）
PYTHONDONTWRITEBYTECODE=1 SAGE_SOUL_ROOT=/nonexistent python3 scripts/gate.py --full

# Mode B：联调模式（存在兄弟 Sage-Native-soul 目录，实测 51/51 契约 SHA-256 校验）
PYTHONDONTWRITEBYTECODE=1 SAGE_SOUL_ROOT=../Sage-Native-soul python3 scripts/gate.py --full
```

## 常用命令

### 1) Skill 结构校验

```bash
PYTHONDONTWRITEBYTECODE=1 python3 skills/lute-skills-creator/scripts/validate-skill.py ./path/to/skill
```

### 2) 结构化索引同步

```bash
PYTHONDONTWRITEBYTECODE=1 python3 layout/scripts/sync_skills.py
```

### 3) Store 工作流包单测与负向注入回归

```bash
PYTHONDONTWRITEBYTECODE=1 PYTHONPATH=. src/backend/.venv/bin/python -m pytest tests/test_store_workflow_pack.py -q
```

### 4) 评估与优化（按需）

```text
/lute-skills-eval /path/to/skill
/lute-skills-opt /path/to/report
```

## 维护原则

- 目录名与 `SKILL.md` frontmatter 的 `name` 保持一致
- `SKILL.md` 保持简洁，细节尽量放到 `references/`、`examples/`、`scripts/`
- 孵化区的 `test/` 只存实际学习总结内容，不存评估报告
- 发布前至少完成一次评估和一次优化闭环

## 许可证

见 [LICENSE](LICENSE)。
