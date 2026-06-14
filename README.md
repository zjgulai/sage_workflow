# lute_skills_starlink

## English Summary

`lute_skills_starlink` is an engineering-oriented repository for AI Agent Skills.

It includes:

- Production-ready skills in `skills/`
- An incubation area in `under_review_skill/` for fast iteration
- A structured skills index in `layout/`
- Universal Skill Schema documentation in `docs/`

The operating model is:

1. Draft and test skills in `under_review_skill/`
2. Run evaluation and optimization loops
3. Promote qualified skills into `skills/` for release

Current incubation state:

- `under_review_skill/lute-skills-security-validator/` is under review for pre-install, pre-ingestion, and pre-promotion Skill security audits.
- `skills/lute-llm-tech-research/` has been promoted to the formal skills area for daily practical research briefs about Cursor, Claude Code, Claude Code Skills, and adjacent workflows.

`lute_skills_starlink` 是一个面向 AI Agent Skill 工程化的仓库，包含：

- 正式可发布的 Skills（`skills/`）
- 预发布孵化区（`under_review_skill/`）
- 结构化索引与同步脚本（`layout/`）
- Universal Skill Schema 相关文档（`docs/`）

项目目标是把“Skill 创建 -> 评估 -> 优化 -> 发布”做成可持续迭代的闭环，并把结构化 Skill、图谱和路由规则产品化为 Cross-Border Growth OS。

当前项目级状态索引见 `docs/workflows/workflow-project-current-state-index-stable.md`。
当前产品实现状态见 `docs/product/product-status-cross-border-growth-os-stable.md`。

## 仓库结构

```text
lute_skills_starlink/
├── README.md
├── CLAUDE.md
├── docs/
│   └── universal-skill-schema.md
├── layout/
│   ├── skills_structure.csv       # 81 skills 完整索引
│   ├── README.md
│   └── scripts/sync_skills.py
├── skills/
│   ├── CBEC_CROSS_BORDER_SKILLS_GRAPH.md
│   ├── CBEC_SKILLS_GRAPH.md
│   ├── ECOMMERCE_OPERATION_GRAPH.md
│   ├── KNOWLEDGE_ENGINEERING_GRAPH.md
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
| Skill 评估器 | `skills/lute-skills-eval/` | 基于六维度对 Skill 质量打分并生成评估输出 |
| Skill 优化器 | `skills/lute-skills-opt/` | 根据评估结果给出优化策略与修复路径 |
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

## 当前孵化状态

当前仍停留在 `under_review_skill/` 的重点 Skill：

- `under_review_skill/lute-skills-security-validator/`：review 状态，用于第三方或内部 Skill 的安装前、入库前、晋升前安全审计。正式晋升前仍需补齐真实审计样例和 tests。

最近一次晋升：

- `skills/lute-llm-tech-research/`：每日跟踪 Cursor、Claude Code、Claude Code Skills 及相邻主题，输出“值得学习、可立即实践”的 Markdown 总结。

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

### 4) 当前质量门禁

```bash
(cd src/backend && uv run pytest)
python3 -m pytest tests/layout
find skills -path '*/tests/test_*.py' -type f -print0 \
  | sort -z \
  | xargs -0 python3 -m pytest
python3 layout/scripts/validate_graph_consistency.py
python3 layout/scripts/sync_skills.py --dry-run
python3 layout/scripts/sync_master_index.py --dry-run
(cd src/frontend && pnpm typecheck && pnpm build && pnpm test:e2e)
```

## 维护原则

- 目录名与 `SKILL.md` frontmatter 的 `name` 保持一致
- `SKILL.md` 保持简洁，细节尽量放到 `references/`、`examples/`、`scripts/`
- 孵化区的 `test/` 只存实际学习总结内容，不存评估报告
- 发布前至少完成一次评估和一次优化闭环

## 许可证

见 [LICENSE](LICENSE)。
