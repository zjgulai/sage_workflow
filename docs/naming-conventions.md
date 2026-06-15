---
title: Skill 命名规范
doc_type: workflow
module: skills-governance
topic: naming-conventions
status: stable
created: 2026-05-31
updated: 2026-05-31
owner: self
source: human+ai
---

# Skill 命名规范（Naming Conventions）

> 本文档是 Skill 命名的**单一权威源**。新增 Skill 前必须查阅本表，命名冲突时以本表为准。

## 总则

- 全部小写 + 连字符（kebab-case），禁止下划线和大写字母
- 格式：`{前缀}-{动作/对象}-{后缀}`（前缀必填，后缀按规则选）
- 长度建议 ≤ 40 字符，最长不超过 64
- 名称必须与目录名完全一致

## 前缀字典（业务域 / 工具域）

| 前缀 | 全称 | 域归属 | 示例 |
|------|------|--------|------|
| `cbec-` | Cross-Border E-Commerce | 跨境电商专题（含品类视角） | `cbec-amazon-listing-expert` |
| `ecom-` | E-Commerce Operation | 通用电商运营（报告、监控、CSV 处理） | `ecom-daily-report` |
| `scm-` | Supply Chain Management | 供应链 | `scm-supplier-evaluator` |
| `seo-` | Search Engine Optimization | 通用 SEO/GEO | `seo-geo-optimizer` |
| `so-` | Sales Operation | 销售运营（Amazon Listing/PPC 等） | `so-amazon-ppc-analyzer` |
| `mkt-` | Marketing | 营销内容生成 | `mkt-cold-email` |
| `bm-` | Brand Marketing | 品牌营销 | `bm-brand-voice-extractor` |
| `da-` | Data Analytics | 数据分析 | `da-ecom-insights` |
| `pp-` | Product Planning | 产品规划 | `pp-jtbd-analyzer` |
| `gtm-` | Go-To-Market | GTM 规划 | `gtm-icp-profiler` |
| `voc-` | Voice of Customer | 用户声音 | `voc-single-post-intelligence-mining` |
| `kee-` | Knowledge Engineering Engine | 知识工程 | `kee-semantic-document-chunker` |
| `lute-` | Lute Toolkit | 元工具（Skill 创建/评估/优化/管理） | `lute-skills-creator` |
| `file-` | File Operations | 文件操作 | `file-history-manager` |
| `data-` | Data Engineering | 数据工程 | `data-web-scrapy-designer` |

### 新增前缀规则

要新增前缀必须满足**全部**三条：
1. 现有前缀均无法准确归属
2. 至少有 3 个候选 Skill 共享该前缀（避免一次性前缀）
3. 在本文件 PR 中正式登记后才能使用

## 后缀规则（动作 / 角色）

每个动作只允许**一个**规范后缀。同义词必须统一。

| ✅ 规范后缀 | ❌ 禁止使用的同义后缀 | 含义 |
|------------|--------------------|------|
| `-analyzer` | `-analysis`, `-analyser` | 分析类 |
| `-optimizer` | `-optimization`, `-optimisation`, `-optimiser` | 优化类 |
| `-evaluator` | `-evaluation`, `-assessor`, `-assessment` | 评估类 |
| `-generator` | `-generation`, `-creator`（除非是元工具） | 生成类 |
| `-tracker` | `-tracking`, `-monitor`（区分见下） | 持续跟踪（含历史快照） |
| `-monitor` | `-monitoring`, `-watcher` | 实时监控（含告警） |
| `-forecaster` | `-forecast`, `-forecast-expert`, `-prediction` | 预测类 |
| `-extractor` | `-extraction`, `-extract-tool` | 抽取类 |
| `-classifier` | `-classification`, `-categorizer` | 分类类 |
| `-recommender` | `-recommendation`, `-suggester` | 推荐类 |
| `-validator` | `-validation`, `-checker` | 验证类 |
| `-reporter` | `-report`（除非是产物名）| 报告生成 |
| `-planner` | `-planning`, `-scheduler` | 规划类 |
| `-router` | `-routing`, `-dispatcher` | 路由类 |
| `-designer` | `-design`, `-architect` | 设计类 |
| `-hub` | `-orchestrator`, `-center` | 主控/路由聚合 |

### tracker vs monitor 的区分

| 维度 | `-tracker` | `-monitor` |
|------|-----------|-----------|
| 主要任务 | 持续记录 + 历史快照 + 趋势 | 实时检测 + 阈值告警 |
| 典型例子 | `scm-logistics-tracker`（物流位置历史） | `so-amazon-competitor-monitor`（竞品异动告警） |

如果一个 Skill 既要跟踪又要告警，**优先用 `-monitor`** 并在 description 中说明含历史能力。

## 名称冲突检查清单（必做）

新增 Skill 前必须执行：

```bash
# 1. 同名检查
ls skills/ | grep "{name}"

# 2. 同义后缀检查（避免 evaluator/evaluation 并存）
SUFFIX_BASE="{your-name-without-suffix}"
ls skills/ | grep "$SUFFIX_BASE"

# 3. 跨前缀重叠检查（避免 bm-seo-geo-optimizer vs seo-geo-optimizer）
CORE="{name-without-prefix}"
ls skills/ | grep "$CORE"
```

如任一返回结果非空，必须在 PR 描述中说明：
- 是否真的不同（领域/输入/输出差异）
- 还是应该合并 / 弃用旧的

## 反模式（已知教训）

### ❌ 用第三方工具名命名

```
cbec-jungle-scout-analyzer       # 绑定 Jungle Scout 工具，工具失效则 Skill 失效
```

**改进**：使用能力名 `cbec-product-data-analyzer`，在 description 中写"可接 Jungle Scout / Helium 10 / Sorftime / CSV 等数据源"。

### ❌ 用品牌/公司名命名

```
cbec-momcozy-listing-expert      # 把私有上下文写进通用 Skill 名
```

**改进**：保持通用名（`cbec-amazon-listing-expert`），把 Momcozy 上下文放 `references/business-context.md`。详见 `docs/repo-layout.md` 的"私有上下文与公开 Skill 解耦原则"。

### ❌ 同义后缀并存

```
scm-supplier-evaluator     ← 中文完整版
scm-supplier-evaluation    ← 英文模板占位（重复）
```

**改进**：见 `docs/skill-deprecation.md` 第 1 节。

### ❌ `-expert` 作为后缀

```
scm-inventory-forecast-expert
```

**改进**：用规范后缀 `-forecaster`。"expert" 是营销词，不携带语义。

## 历史遗留命名修复建议

| 当前名称 | 问题 | 建议名 | 处理路径 |
|----------|------|--------|----------|
| `scm-supplier-evaluation` | 与 `scm-supplier-evaluator` 同义重复 | 已归档 | `archive/2026-06/` |
| `scm-inventory-forecast-expert` | `-expert` + 与 forecaster 重复 | 已归档 | `archive/2026-06/` |
| `bm-seo-geo-optimizer` | 与 `seo-geo-optimizer` 重复 | 已归档 | `archive/2026-06/` |
| `cbec-jungle-scout-analyzer` | 绑定第三方工具名 | 已重命名 `cbec-product-data-analyzer` | `skills/cbec-product-data-analyzer/` |
| `scm-logistics-tracker` + `scm-logistics-optimizer` | 容易误判为重复 | 双 Skill 保留：tracker=状态追踪，optimizer=方案优化 | 见 deprecation 第 4 节 |
| `so-amazon-listing-optimizer` + `cbec-amazon-listing-expert` | 通用模板与私有上下文版易混淆 | 双 Skill 保留，按上下文路由 | 见 deprecation 第 5 节 |

## 与其他文档的关系

- 目录规范 → `docs/universal-skill-schema.md`
- 重复 Skill 处理 → `docs/skill-deprecation.md`
- 仓库布局 → `docs/repo-layout.md`
- 本文件仅规定 Skill **名称**层面的规则
