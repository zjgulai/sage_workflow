---
title: Skills 结构化管理说明
doc_type: workflow
module: skills-governance
topic: layout-management
status: stable
created: 2026-05-31
updated: 2026-06-28
owner: self
source: human+ai
---

# Skills 结构化管理说明（layout）

本文档说明 `layout/skills_structure.csv` 的用途、字段定义、同步流程和维护规范。

## 当前基线（已同步）

- Skills 总数：**74**
- 数据来源：`skills/*/SKILL.md`
- 主数据文件：`layout/skills_structure.csv`
- 验证基线：`origin/main` commit `05b068d363c424da1038c2da00849b6953d75412`
- 状态日期：2026-06-28

## 统计快照

### 1. 业务领域分布

| 业务领域 | 数量 |
|---|---:|
| 跨境电商 | 60 |
| Skill管理 | 5 |
| 知识工程 | 4 |
| 文档处理 | 2 |
| 开发工具 | 1 |
| 数据分析 | 1 |
| 数据洞察 | 1 |

### 2. 复杂度分布

| complexity | 数量 |
|---|---:|
| standard | 40 |
| complex | 30 |
| minimal | 4 |

### 3. 技术类型 Top

| tech_type | 数量 |
|---|---:|
| Marketing | 9 |
| Orchestrator | 5 |
| SalesOperations | 5 |
| BusinessAnalytics | 4 |
| Analyzer | 4 |
| BrandMarketing | 3 |
| ProductPlanning | 3 |
| DataAnalytics | 2 |
| Utility | 2 |
| GTMPromotion | 2 |
| Parser | 2 |
| SkillManagement | 2 |

### 4. Skill 命名前缀分布

| 前缀 | 数量 |
|---|---:|
| `cbec-` | 14 |
| `mkt-` | 10 |
| `ecom-` | 7 |
| `kee-` | 7 |
| `seo-` | 6 |
| `lute-` | 5 |
| `scm-` | 5 |
| `so-` | 5 |
| `da-` | 4 |
| `bm-` | 3 |
| `gtm-` | 3 |
| `pp-` | 3 |
| `file-` | 1 |
| `voc-` | 1 |

## 文件结构

```text
layout/
├── skills_structure.csv
├── skills_master_index.yaml
├── routing_rules.yaml
├── ke_config.yaml
├── README.md
└── scripts/
    ├── sync_skills.py
    ├── sync_master_index.py
    ├── validate_graph_consistency.py
    ├── plan_production_readonly_evidence.py
    ├── build_l3_readonly_evidence_registry.py
    ├── plan_l3_batch3_candidate_strategy.py
    ├── validate_l3_batch3_user_export_manifest.py
    ├── collect_l3_batch3_manifest_evidence_package.py
    ├── plan_l4_authorization_boundary.py
    └── plan_historical_skill_name_governance.py
```

## `skills_structure.csv` 字段定义

| 字段 | 说明 |
|---|---|
| `business_domain` | 业务域 |
| `tech_type` | 技术类型 |
| `name` | skill 名称，应与目录名一致 |
| `description` | 技能简介，通常来自 `SKILL.md` frontmatter |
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

## 同步流程

```bash
python3 layout/scripts/sync_skills.py --repo-root . --dry-run
python3 layout/scripts/sync_master_index.py --repo-root . --dry-run
python3 layout/scripts/validate_graph_consistency.py
```

执行真实同步前先确认：

- `skills/` 目录变更属于当前任务范围。
- `layout/skills_structure.csv` 没有无关人工编辑待保留。
- `skills_master_index.yaml` 与图谱文件能通过一致性校验。
- CSV 不含 `[TODO]`。

## 维护建议

- 大批量 skill 变更后同步本文件统计快照。
- evidence package 或 registry 变更后先提交代码/文档，再重新生成 commit-bound JSON/Markdown。
- L2、L3、L4 证据等级必须按字面边界写入 workflow 文档。
