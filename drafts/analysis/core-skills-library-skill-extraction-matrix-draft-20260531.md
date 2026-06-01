---
title: Core Skills Library Skill 萃取矩阵
doc_type: analysis
module: core-skills-library
topic: skill-extraction-ingestion
status: draft
created: 2026-05-31
updated: 2026-06-01
owner: self
source: human+ai
---

# Core Skills Library Skill 萃取矩阵

## 1. 目标

从 `core_skills_library/` 中提取可复用的核心能力，判断是否应新建 Skill、合并到既有 Skill、归档为参考资料，或保留为待验证素材。

本轮采用先去重、再试跑、后发布的路径。多数来源与现有 `skills/` 能力重叠，直接入库会制造重复能力、检索噪音和维护负担；C02、C04、C08 已在 under_review 试跑和评估通过后晋升为正式 Skill。本轮纳入范围内无剩余未决核心 Skill。

## 2. 范围

纳入本轮分析的来源：

| 来源 | 类型 | 初步状态 |
|---|---|---|
| `core_skills_library/reddit帖子到反直觉洞察工作流.md` | 单帖洞察工作流 | 高度重叠，优先合并 |
| `core_skills_library/市场调研与分析库/company-research/` | 公司研究 Skill 包 | 具备独立候选价值 |
| `core_skills_library/市场调研与分析库/competitive-landscape-analysis/` | 竞争格局 Skill 包 | 与既有竞品 Skill 重叠，需要 RED 证明 |
| `core_skills_library/市场调研与分析库/cross-border-product-selection/SKILL.md` | 跨境选品 Skill | 具备局部独立候选价值 |
| `core_skills_library/市场调研与分析库/review-analyst-agent/SKILL.md` | 评论分析 Agent | 与 VOC Skill 重叠，优先合并 |
| `core_skills_library/市场调研与分析库/review-summarizer/SKILL.md` | 评论总结 Skill | 与 VOC/Sentiment Skill 重叠，优先合并 |
| `core_skills_library/agent-skill-designer/` | Skill 设计方法与测试资料 | 与 `lute-skills-creator`、`lute-skills-eval` 重叠，优先合并 |
| `core_skills_library/集成算法01-使用场景及原理实例.md` | 集成学习知识文档 | 可萃取为业务建模 advisor |
| `core_skills_library/算法模型库/预测类/GBDT/` | GBDT 原理与案例 | 可萃取为业务建模 advisor |

不纳入本轮：

- 批量迁移 `core_skills_library/` 目录结构。
- 删除或归档原始来源文件。
- 直接把来源文档原样复制为 Skill。
- 未经 RED cases、真实试跑和内容评估，直接发布到 `skills/` 正式目录。

## 3. 判定标准

| 维度 | 入库要求 |
|---|---|
| 独立性 | 能解决现有 Skill 不能稳定解决的问题 |
| 可触发性 | `description` 能被明确场景触发，不靠文件名记忆 |
| 可执行性 | 有清晰步骤、输入、输出、质量门槛 |
| 非重复性 | 与现有 Skill 的边界能用反例说明 |
| 可验证性 | 至少有 RED case、doctor、严格校验、真实任务试跑 |
| 可维护性 | 不依赖当前对话上下文，不绑定不存在的工具 |

## 4. 萃取矩阵

| ID | 来源 | 核心能力 | 现有重叠 | 判定 | 目标位置 | RED 证明点 |
|---|---|---|---|---|---|---|
| C01 | `reddit帖子到反直觉洞察工作流.md` | 从单个 Reddit 帖子抽取表层事实、深层动机、情绪冲突、反直觉洞察、业务建议 | `skills/voc-single-post-intelligence-mining/` 已覆盖单帖生态、证据分层、反直觉洞察、业务动作 | 不新建 Skill，已合并增强 | `skills/voc-single-post-intelligence-mining/` 的 references、examples、tests | 已补固定输出模板、decision rules、failure modes、examples，以及 3+ 反直觉洞察与业务动作要求 |
| C02 | `company-research/` | 公司研究深度分层、来源分级、多源交叉验证、可信度标注、洞察格式化 | `pp-competitor-intelligence`、`pp-product-research-matrix` 有部分市场研究能力，但公司级尽调深度不足 | 新建发布，已完成 under_review 试跑和评估 | `skills/company-research/` | 既有 Skill 是否无法按 L1-L4 深度、source tier、confidence、query matrix 产出公司研究报告 |
| C03 | `competitive-landscape-analysis/` | 竞争格局建模、维度拆解、反向洞察、质量门槛 | `skills/pp-competitor-intelligence/` 已覆盖通用竞品情报 | 不新建，合并增强 | `skills/pp-competitor-intelligence/` | 已补竞争格局模式、深度等级、反向洞察、应做/不应做和 RED cases |
| C04 | `cross-border-product-selection/SKILL.md` | Amazon 详情页优先、SKU 级展开、变体和图片校验、跨境选品证据结构化 | `data-web-scrapy-designer`、`da-amazon-sorftime-research`、`pp-product-research-matrix` 有采集或调研能力 | 新建发布，已完成 under_review 试跑和评估 | `skills/cross-border-product-selection/` | 已补 detail-page-first、SKU expansion、image validation、hard gates、RED cases、真实详情页试跑和 92/100 内容评估 |
| C05 | `review-analyst-agent/SKILL.md` | 多 Agent 评论分析、情绪/投诉/赞誉/功能/行动建议拆解 | `cbec-customer-voice-analyzer`、`da-voc-sentiment-analyzer` 已覆盖 VOC 与情绪分析 | 不新建，合并增强 | `skills/da-voc-sentiment-analyzer/` | 已补 review intelligence mode、priority matrix、action plan 和 RED cases，并移除 `AskUserQuestion` 工具绑定 |
| C06 | `review-summarizer/SKILL.md` | 多平台评论抓取、情绪统计、pros/cons、recurring themes | `da-voc-sentiment-analyzer` 已覆盖评论情绪和痛点分析 | 不新建，合并增强 | `skills/da-voc-sentiment-analyzer/` references/tests | 已补 aspect-based sentiment、top pros/cons、feature requests、recommendation signals |
| C07 | `agent-skill-designer/` | Skill 设计、边界测试、加载测试、描述质量、反模式检查 | `lute-skills-creator`、`lute-skills-eval` 已覆盖 Skill 创建和评估 | 不新建 Skill，已拆分合并 | `skills/lute-skills-creator/`、`skills/lute-skills-eval/` | 已补设计边界、gotchas 维护规则、loading/routing eval 模板、negative loading 和 boundary cases |
| C08 | `集成算法01-使用场景及原理实例.md`、`算法模型库/预测类/GBDT/` | 把集成学习、GBDT、业务预测、用户分群、复购/流失建模翻译成电商业务建模建议 | 现有数据分析 Skill 有零散模型术语，但没有完整业务建模 advisor | 新建发布，已完成 under_review 试跑和评估 | `skills/da-ecommerce-ml-modeling-advisor/` | 已补 RED cases：复购预测、库存补货误触发、经营复盘误触发、训练部署边界、AUC-only 拒绝、VOC 聚类模型误用 |

## 5. 执行顺序

| 批次 | 工作项 | 输出 | 状态 |
|---|---|---|---|
| B01 | 建立萃取矩阵与去重判断 | 本文件 | 已完成：矩阵和去重判断 |
| B02 | 执行 C01 VOC 单帖洞察合并 | 更新既有 Skill references/examples/tests | 已完成：合并增强 `voc-single-post-intelligence-mining` |
| B03 | 执行 C02 company-research 候选入库 | `skills/company-research/` + RED cases | 已完成：正式发布 |
| B04 | 执行 C03/C04 市场与选品对照评估 | 合并补丁或候选 Skill | 已完成：C03 合并增强，C04 正式发布 |
| B05 | 执行 C05/C06 评论分析合并 | 更新 VOC/Sentiment Skill | 已完成：合并增强 `da-voc-sentiment-analyzer` |
| B06 | 执行 C08 电商 ML 建模 advisor RED | 新候选 Skill 或拒绝入库记录 | 已完成：正式发布 |
| B07 | 执行 C07 Skill 设计资料合并 | 更新 `lute-skills-creator`、`lute-skills-eval` | 已完成：拆分合并到 creator/eval |

## 6. 入库闭环 Todo

每个候选能力按以下闭环执行：

- 提取来源文档的能力边界、触发场景、输入、输出、质量门槛。
- 搜索 `skills/`、`under_review_skill/`、`examples/`，确认是否已有同类 Skill。
- 写出 duplicate map，说明新建、合并、增强或拒绝入库的理由。
- 设计至少 3 个 RED cases，覆盖误触发、边界任务和高价值正例。
- 如需新建，先进入 `under_review_skill/<skill-name>/`，不直接进入 `skills/`。
- 编写或更新 `SKILL.md`，确保 `description` 只表达触发条件，不塞长流程。
- 补充必要的 `references/`、`examples/`、`tests/`，避免把长文档塞进主 Skill。
- 运行 `python3 skills/lute-skills-doctor/scripts/skill-doctor.py <skill-path> --check`。
- 运行 `python3 skills/lute-skills-creator/scripts/validate-skill.py <skill-path> --strict`。
- 运行对应 eval，目标分数不低于 85 且无 schema error。
- 对失败项执行一次 opt，不靠降低标准通过。
- 用至少 1 个真实任务试跑，记录输入、输出、问题和修正。
- 通过后再从 `under_review_skill/` 晋升到 `skills/`。
- 若变更正式 `skills/`，运行 `python3 layout/scripts/sync_skills.py`。
- 若同步了正式 Skill 索引，运行 `python3 layout/scripts/sync_master_index.py`。
- 运行 `python3 layout/scripts/validate_graph_consistency.py`。
- 更新相关 README 或 docs，避免入口失效。
- 对已萃取来源做保留、归档或标注处理，避免重复萃取。
- 按逻辑批次提交，每个提交只表达一个入库决策。

## 7. 本轮闭环结果

| ID | 入库方式 | 目标资产 | 提交 | 当前状态 |
|---|---|---|---|---|
| C01 | 合并增强 | `skills/voc-single-post-intelligence-mining/` | `70bc5cd` | 正式 Skill 已增强 |
| C02 | 新建发布 | `skills/company-research/` | `fb5d854` + `1a609b6` + `0303221` | 正式 Skill 已发布，评估 91/100，索引和图谱已同步 |
| C03 | 合并增强 | `skills/pp-competitor-intelligence/` | `2e45154` | 正式 Skill 已增强 |
| C04 | 新建发布 | `skills/cross-border-product-selection/` | `2e45154` + `4cbcd8d` + `2bd05f3` | 正式 Skill 已发布，评估 92/100，索引和图谱已同步 |
| C05/C06 | 合并增强 | `skills/da-voc-sentiment-analyzer/` | `2ae3325` | 正式 Skill 已增强 |
| C07 | 拆分合并 | `skills/lute-skills-creator/`、`skills/lute-skills-eval/` | `b1d68a9` | 正式 Skill 已增强 |
| C08 | 新建发布 | `skills/da-ecommerce-ml-modeling-advisor/` | `4d4bb47` + `9016635` + `37aba49` | 正式 Skill 已发布，评估 93/100，索引和图谱已同步 |

## 8. 发布后观察项

- `company-research` 已补 1 个真实 L2 样本；后续只在真实使用反馈出现时补 L3/L4。
- 对 `cross-border-product-selection` 保留发布后复验记录；后续优先补 1 个公开或授权 Amazon ASIN 样本。
- 对 `da-ecommerce-ml-modeling-advisor` 保留发布后复验记录；后续只在真实使用反馈出现时迭代。
- 晋升正式 `skills/` 时必须同步 `layout/skills_structure.csv`、`layout/skills_master_index.yaml` 和图谱一致性校验。
- 未出现新的来源文档或明确失败证据前，不再重复萃取同一批 `core_skills_library/` 资料。

## 9. 收尾审计

| 检查项 | 结果 |
|---|---|
| `core_skills_library/` 纳入来源 | 9 类来源均已判定：3 个新建发布，4 类合并增强，0 个待决策 |
| `under_review_skill/` 活跃候选 | 无活跃候选 |
| 正式 Skill 索引 | `layout/skills_structure.csv` 已同步到 81 个 Skill |
| 图谱索引 | `layout/skills_master_index.yaml` 已同步到 60 个 graph code |
| 路由图谱 | `CPS -> PRM` 已接入 CBEC 选品工作流 |
| 最终验证 | `skill-doctor`、`validate-skill --strict`、`validate_graph_consistency.py` 均通过 |
