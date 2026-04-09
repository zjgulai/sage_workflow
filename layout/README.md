# Skills 结构化管理说明（layout）

本文档说明 `layout/skills_structure.csv` 的用途、字段定义、同步流程和维护规范。

## 当前基线（已同步）

- Skills 总数：**76**
- 数据来源：`skills/*/SKILL.md`（由 `layout/scripts/sync_skills.py` 解析）
- 最近同步目标文件：`layout/skills_structure.csv`

## 统计快照

### 1) 业务领域分布

| 业务领域 | 数量 |
|---|---:|
| 跨境电商 | 63 |
| Skill管理 | 4 |
| 知识工程 | 4 |
| 文档处理 | 2 |
| 开发工具 | 1 |
| 数据分析 | 1 |
| 数据洞察 | 1 |

### 2) 复杂度分布

| complexity | 数量 |
|---|---:|
| minimal | 4 |
| standard | 43 |
| complex | 29 |

### 3) 技术类型 Top（按数量）

| tech_type | 数量 |
|---|---:|
| Marketing | 9 |
| Orchestrator | 5 |
| SalesOperations | 5 |
| Analyzer | 4 |
| BrandMarketing | 4 |
| BusinessAnalytics | 4 |
| ProductPlanning | 3 |
| SupplyChain | 3 |
| DataAnalytics | 2 |
| GTMPromotion | 2 |
| Parser | 2 |
| Utility | 2 |

### 4) Skill 命名前缀分布

| 前缀 | 数量 |
|---|---:|
| `cbec-` / `cbec` | 14 |
| `mkt-` / `mkt` | 10 |
| `ecom-` / `ecom` | 7 |
| `kee-` / `kee` | 7 |
| `scm-` / `scm` | 7 |
| `seo-` / `seo` | 6 |
| `so-` / `so` | 5 |
| `bm-` / `bm` | 4 |
| `da-` / `da` | 4 |
| `lute-` / `lute` | 4 |
| `gtm-` / `gtm` | 3 |
| `pp-` / `pp` | 3 |
| `file-` / `file` | 1 |
| `voc-` / `voc` | 1 |

## 文件结构

```text
layout/
├── skills_structure.csv      # Skills 结构化总表（主数据）
├── skills_master_index.yaml  # 图谱主索引（code -> skill_dir -> capability）
├── routing_rules.yaml        # 路由规则配置
├── ke_config.yaml            # 知识工程配置
├── README.md                 # 本文档
└── scripts/
    └── sync_skills.py        # 自动同步脚本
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

2. 人工校验重点字段：
   - `business_domain`
   - `tech_type`
   - `ecommerce_scenarios`
   - `quick_tip`

3. 如有目录重命名（例如 skill 改名），同步检查并更新：
   - `layout/skills_master_index.yaml`
   - `layout/routing_rules.yaml`（若有引用）

4. 回归检查建议：
   - 确认 `name` 与 `skills/<dir>` 一致
   - 不存在失效目录引用
   - CSV 不含 `[TODO]`（生产态建议）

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
