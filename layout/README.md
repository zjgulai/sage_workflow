---
title: Skills 结构化管理说明
doc_type: workflow
module: skills-governance
topic: layout-management
status: stable
created: 2026-05-31
updated: 2026-06-01
owner: self
source: human+ai
---

# Skills 结构化管理说明（layout）

本文档说明 `layout/skills_structure.csv` 的用途、字段定义、同步流程和维护规范。

## 当前基线（已同步）

- Skills 总数：**81**
- 数据来源：`skills/*/SKILL.md`（由 `layout/scripts/sync_skills.py` 解析）
- 最近同步目标文件：`layout/skills_structure.csv`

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
├── graph-testing/             # 图谱跨链路测试产物和阶段报告
├── skills_structure.csv      # Skills 结构化总表（主数据）
├── skills_master_index.yaml  # 图谱主索引（code -> skill_dir -> capability）
├── routing_rules.yaml        # 路由规则配置
├── ke_config.yaml            # 知识工程配置
├── README.md                 # 本文档
└── scripts/
    ├── sync_skills.py        # 自动同步 CSV
    ├── sync_master_index.py  # 从 CSV 生成全量 master index
    └── validate_graph_consistency.py # 校验索引、路由与图谱引用
```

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
cd /Users/pray/project/lute_skills_starlink/layout
python3 scripts/sync_skills.py
```

2. 同步全量 master index：

```bash
python3 scripts/sync_master_index.py
```

3. 人工校验重点字段：
   - `business_domain`
   - `tech_type`
   - `ecommerce_scenarios`
   - `quick_tip`

4. 如有目录重命名（例如 skill 改名），同步检查并更新：
   - `layout/skills_master_index.yaml`
   - `layout/routing_rules.yaml`（若有引用）

5. 回归检查建议：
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
- 将 `sync_skills.py` + 引用校验纳入 CI（可选）。
