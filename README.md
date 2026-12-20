# sage_workflow

## English Summary

`sage_workflow` is an independent engineering repository for AI Agent Skills, Xpert evidence assets, and the Skill lifecycle workbench. It is the candidate capability supply backend for Sage standard workflows (production, self-check, mapping, evidence trails); runtime execution, AccessPlan issuance and publishing remain with Store/host. Semantic authority lives in `Sage-Native-soul/docs/contracts/`. All outputs are self-tested only (evidence ceiling M2, no independent acceptance); S/L grades are not M grades.

It includes:

- Catalog skills in `skills/` (self-tested; candidate supply layer, not registered)
- An incubation area in `under_review_skill/` for fast iteration
- A structured skills index in `layout/`
- Universal Skill Schema documentation in `docs/`

The operating model is:

1. Draft and test skills in `under_review_skill/`
2. Run evaluation and optimization loops
3. Promote qualified skills into `skills/` for release

Current incubation state:

- `under_review_skill/` holds 3 valid incubation packages: `lute-skills-security-validator`, `skill-forge`, `xpert-wave-runner` (`opinion-impact-level-checklist` and `crisis-statement-approval-checklist` were promoted to `skills/` on 2026-12-11).
- Official Sanbao Market V2 (`generic-skill-catalog-v1`) feed is compiled via `scripts/compile_sanbao_market.py` and served at `GET /api/market/v1/skills.json` (`<=60K` self-contained `SKILL.md`, `<=16` UTF-8 bundle files, zero legacy host leaks). Repo-side catalog compiles to 259/259 installable (251 skills + 8 generated orchestration manuals); the deployed feed still served 251/251 on 2026-12-14 (verified by read-only GET) and only reaches 259 after the next release — see T10 in `docs/plans/sanbao-delivery-v2-tickets.md`.
- Capability map & open backlog ledger: `docs/reviews/capability-map-and-backlog-20261214.md`.
- See `docs/workflows/skill-lifecycle-workflow.md` for the authoritative lifecycle process and `docs/reviews/skill-inventory-20261205.md` for the two-layer skill inventory.

`sage_workflow` 是一个独立的 AI Agent Skill 工程化仓库，包含：

- 正式可发布的 Skills（`skills/`）
- 预发布孵化区（`under_review_skill/`）
- 结构化索引与同步脚本（`layout/`）
- Universal Skill Schema 相关文档（`docs/`）

项目目标是把“Skill 创建 -> 评估 -> 优化 -> 发布”做成可持续迭代的闭环，同时允许在孵化区快速试跑新 skill。

## 独立化迁移

本仓库已按 `docs/migration/2026-12-07-sage-workflow-independence-migration.md` 完成独立化迁移。仓内 `xpert/` 保存 Xpert 正式答案资产，仓内 `sources/` 保存最小外部依赖快照。核心治理构建默认不依赖 `Sage_hub` 兄弟目录或 `~/project/xpert`。

## 仓库结构

```text
sage_workflow/
├── README.md
├── CLAUDE.md
├── docs/
│   └── universal-skill-schema.md
├── layout/
│   ├── skills_structure.csv       # 259 skills 完整索引（259/259 I/O 契约已提取）
│   ├── README.md
│   └── scripts/sync_skills.py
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
| `docs/workflows/` | 生命周期流程规范（唯一权威） |
| `docs/reviews/` | 周复盘与盘点报告 |
| `docs/adr/` | 架构决策记录（ADR-0001 = 本工作台立项） |
| `under_review_skill/` | 孵化区：试跑 + 迭代，过门槛才晋升 |
| `skills/` | 正式区：259 个 catalog skill（含 8 个 `workflow-*` 生成型编排说明书，禁手改） |
| `layout/` | 治理产物：索引 CSV、runtime registry（**禁手改，走 sync 脚本**） |

**贡献入口**：新 skill 一律从 `under_review_skill/` 进；改治理规范先读 `docs/repo-layout.md` 决策树；generated files（`layout/skill_runtime_registry.yaml` 等）只经 `layout/scripts/` 同步，不手改。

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
python3 scripts/compile_sanbao_market.py
python3 scripts/compile_sanbao_market.py --check

# 运行全仓 Fail-Closed 门禁（语法 + 治理 + 路由 + 市场 + Pytest + Pyright + Next.js Build）
python3 scripts/gate.py --full
```

## 常用命令

### 1) Skill 结构校验

```bash
python skills/lute-skills-creator/scripts/validate-skill.py ./path/to/skill
```

### 2) 结构化索引同步

```bash
python layout/scripts/sync_skills.py
```

### 3) 评估与优化（按需）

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
