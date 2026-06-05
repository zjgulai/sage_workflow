---
title: Lute Starlink 项目问题域、工作流与图谱分析
doc_type: analysis
module: project-architecture-diagrams
topic: problem-workflow-and-diagram-map
status: draft
created: 2026-06-04
updated: 2026-06-04
owner: self
source: human+ai
---

# Lute Starlink 项目问题域、工作流与图谱分析

## 1. 一句话定义

`lute_skills_starlink` 当前是一个面向跨境电商品牌团队的 Skill 知识图谱与 AI 工作流中枢：用结构化 Skill 资产、路由规则和前后端工作台，把选品、上市、运营纠偏、供应链控制和阶段汇报转化为可解释、可追溯、可复用的业务工作流。

## 2. 事实 / 推断 / 假设 / 未知

| 类型 | 判断 | 依据 | 可信度 | 验证方式 |
|---|---|---|---|---|
| 事实 | 仓库已有 81 个正式 Skill 目录 | `layout/skills_structure.csv`、`layout/scripts/sync_skills.py --dry-run` | 高 | 重新运行同步 dry-run |
| 事实 | 当前结构化索引包含 64 个跨境电商 Skill | CSV 统计 | 高 | 重新统计 `business_domain` |
| 事实 | 图谱一致性校验通过，包含 60 个图谱 code、48 条路由规则 | `layout/scripts/validate_graph_consistency.py` | 高 | 运行校验脚本 |
| 事实 | 后端已实现只读 Skill Catalog、工作流模板、路由规则和意图路由 API | `src/backend/app/api/routes.py`、`src/backend/app/services/workflows.py` | 高 | API contract test 或 curl |
| 事实 | 前端首页已经表达四类业务信号与图谱路径交互 | `src/frontend/app/page.tsx` | 高 | 本地浏览器访问首页 |
| 推断 | 项目当前最强价值不是“执行自动化”，而是“知识资产产品化和工作流路由” | PRD 明确 MVP 不接满外部 API，架构强调只读源数据和可解释路由 | 高 | 对照 PRD MVP 范围和后端 API |
| 推断 | 横向业务覆盖已从跨境电商扩展到知识工程和 Skill 治理，但产品叙事仍应优先聚焦跨境电商 | 81 个 Skill 中 64 个跨境电商，5 个知识工程，5 个 Skill 管理 | 中高 | 统计业务域分布和用户任务链 |
| 假设 | 后续用户会把本系统用于阶段性汇报、产品复盘和路线图评审 | 已有稳定工作流文档定义阶段性汇报闭环 | 中 | 通过真实汇报任务验证 |
| 假设 | 管理层更关心可解释决策链，而不是单个 Skill 的调用细节 | PRD 目标用户包含品牌负责人，成功指标强调工作流完成质量 | 中 | 通过汇报访谈和演示反馈验证 |
| 未知 | 是否已有真实订单、广告、库存、VOC 数据接入当前 Web 工作台 | 当前代码主要读取仓库资产，没有发现数据库和上传执行闭环落地 | 中 | 检查后续 `uploads`、`workflow-runs`、`reports` 实现 |
| 未知 | 外部平台 API 接入优先级 | PRD 明确 MVP 暂不接满 Amazon/Keepa/Reddit/YouTube/eBay | 中 | 结合业务试点数据和安全边界确定 |

## 3. 当前项目工作流理解

项目由四层组成。

| 层级 | 当前资产 | 核心职责 |
|---|---|---|
| Skill 资产层 | `skills/`、`core_skills_library/`、`under_review_skill/` | 沉淀可复用能力单元，支持正式发布、孵化和价值萃取 |
| 图谱索引层 | `layout/skills_structure.csv`、`skills_master_index.yaml`、`routing_rules.yaml` | 把 Skill 转成可检索、可路由、可校验的结构化知识图谱 |
| 应用服务层 | FastAPI `SkillIndexService`、`WorkflowService`、`RoutingRulesService` | 读取源数据并暴露 API，不在前端散解析仓库文件 |
| 体验表达层 | Next.js 首页、驾驶舱、Workflow Planner、Skill Catalog | 把业务信号、推荐路径、证据缺口和下一步动作展示给用户 |

当前工作流主线是：

```text
业务信号
-> 意图识别与工作流匹配
-> Skill 节点推荐
-> 输入缺口提示
-> 输出物定义
-> 阶段性汇报和后续工作流
-> Skill / 图谱 / 文档复盘
```

## 4. 横向问题域

### 4.1 选品与机会判断

| 小类问题 | 典型触发 | 当前可用 Skill / 数据 | 工作流 |
|---|---|---|---|
| 类目是否值得进入 | 目标类目、竞品 ASIN、Sorftime 数据不完整 | `da-amazon-sorftime-research`、`cross-border-product-selection`、`pp-product-research-matrix` | 收集市场信号 -> 竞品拆解 -> 机会评分 -> Go / Hold / No-Go |
| 用户需求是否真实 | VOC 样本少、需求表达不稳定 | `pp-jtbd-analyzer`、`da-voc-sentiment-analyzer`、`cbec-customer-voice-analyzer` | VOC 聚合 -> JTBD 提炼 -> 需求质量验证 -> 风险标签 |
| 差异化空间是否足够 | 头部品牌占位强、属性趋同 | `pp-competitor-intelligence`、`cbec-bestseller-pattern-analyzer`、`cbec-product-attribute-analyzer` | 竞品拆解 -> 遗憾空间 -> 属性组合 -> 差异化方案 |

### 4.2 上市与增长

| 小类问题 | 典型触发 | 当前可用 Skill / 数据 | 工作流 |
|---|---|---|---|
| 上市节奏不清晰 | 产品准备上市但渠道、预算、内容不一致 | `gtm-gtm-strategy-planner`、`gtm-icp-profiler` | 产品定位 -> ICP -> GTM 路线图 -> 首发节奏 |
| 品牌语调不稳定 | 多平台内容风格割裂 | `bm-brand-voice-extractor`、`bm-marketing-content-suite` | ICP -> 语调约束 -> 内容资产包 -> 渠道复用 |
| 外联与内容脱节 | 触达动作没有承接产品证据 | `gtm-outreach-automation`、`seo-geo-optimizer` | 内容包 -> 外联任务 -> SEO/GEO 资产 -> 效果复盘 |

### 4.3 销售运营与转化纠偏

| 小类问题 | 典型触发 | 当前可用 Skill / 数据 | 工作流 |
|---|---|---|---|
| PPC 花费上升 | ACOS 上升、搜索词浪费 | `da-ecom-insights`、`so-amazon-ppc-analyzer` | 订单/广告数据 -> 异常定位 -> 否定词/出价动作 -> 复盘 |
| Listing 转化下降 | 点击有但购买少、评价承诺不匹配 | `so-amazon-listing-optimizer`、`da-voc-sentiment-analyzer` | Listing 快照 -> VOC 痛点 -> 卖点重排 -> 修复队列 |
| 价格与竞品压力 | 价格漂移、毛利被挤压 | `so-amazon-competitor-monitor`、`ecom-platform-price-monitor` | 竞品/价格监控 -> 风险阈值 -> 护栏建议 -> 调整记录 |

### 4.4 供应链与库存控制

| 小类问题 | 典型触发 | 当前可用 Skill / 数据 | 工作流 |
|---|---|---|---|
| 断货窗口暴露 | 销量增长、交期偏移、FBA 库存下降 | `scm-inventory-forecaster`、`da-ecom-insights` | 历史销量 -> 预测 -> 补货点 -> 安全库存带 |
| 供应商风险不透明 | 供应能力、交期、质量不稳定 | `scm-supplier-evaluator` | 供应商资料 -> 风险评级 -> 备选方案 -> 跟进任务 |
| 物流异常无法提前暴露 | 在途延迟、平台履约风险 | `scm-logistics-optimizer`、`scm-logistics-tracker` | 物流上下文 -> 异常识别 -> 优化建议 -> 异常队列 |

### 4.5 Skill 治理与入库闭环

| 小类问题 | 典型触发 | 当前可用 Skill / 数据 | 工作流 |
|---|---|---|---|
| 新 Skill 质量不稳定 | 日报、资料、临时方法沉淀为 Skill | `lute-skills-creator`、`lute-skills-doctor`、`lute-skills-eval`、`lute-skills-opt` | 价值萃取 -> 草稿 Skill -> 结构诊断 -> 评估优化 -> 入库 |
| 图谱引用漂移 | Skill 改名、目录迁移、路由 code 失效 | `layout/scripts/validate_graph_consistency.py` | 同步索引 -> 校验 master index -> 校验路由 -> 校验图谱引用 |
| 阶段成果不可复用 | 汇报材料散落、PPT/视频与事实不一致 | 阶段性汇报工作流 | 事实边界 -> 价值分析 -> 表格/PPT/视频 -> 验证计划 |

## 5. 纵向价值链

| 阶段 | 输入 | 转换机制 | 输出 | 当前状态 |
|---|---|---|---|---|
| 1. 信号进入 | 业务异常、目标、数据文件、日报、用户反馈 | 用户选择业务信号或输入意图 | 目标工作流 | 部分已在首页和 `/route-intent` 表达 |
| 2. 结构化识别 | Skill CSV、master index、routing rules | `SkillIndexService`、`WorkflowService` | 可用节点、入口 skill、下一步 | 已实现只读 API |
| 3. 证据补齐 | ASIN、VOC、订单 CSV、PPC、库存、供应商 | 工作流 required inputs | 缺失输入清单 | 当前为提示层，未见完整上传执行闭环 |
| 4. 分析/执行 | 选品、GTM、运营、供应链 Skills | Skill 链路和路由规则 | 报告骨架、动作项、风险账本 | MVP 目标，当前部分为文档和前端演示 |
| 5. 汇报输出 | 事实、推断、指标、路线图 | 阶段性汇报工作流 | PPT、视频、行动计划 | 已有稳定 workflow 文档 |
| 6. 治理复盘 | 执行结果、评估报告、图谱校验 | sync / validate / eval / opt | Skill 入库、图谱更新、技术债清单 | 已有脚本和治理文档 |

## 6. 问题解决工作流矩阵

| 大类问题 | 标准工作流 | 首要指标 | 输出物 | 关键风险 |
|---|---|---|---|---|
| 选品决策 | 市场数据 -> 竞品/VOC -> JTBD -> 机会评分 -> Go/No-Go | 机会评分可解释率、证据完整率 | 机会评分卡、风险账本 | VOC 样本不足导致过度判断 |
| GTM 上市 | 产品定位 -> ICP -> 品牌语调 -> 内容包 -> 外联队列 | 上市任务覆盖率、内容一致性 | GTM 路线图、ICP 卡、内容资产 | 内容生成脱离真实定位 |
| 运营纠偏 | 订单/广告/价格/VOC -> 异常诊断 -> Listing/PPC 动作 -> 复盘 | ACOS 异常识别率、行动项完成率 | KPI 复盘、修复队列 | 没有真实广告数据时只能做框架 |
| 供应链控制 | 历史销量 -> 库存预测 -> 供应商评级 -> 物流异常 -> 补货动作 | 断货预警提前量、补货点可信度 | 安全库存带、异常队列 | 交期和库存口径不统一 |
| Skill 入库 | 资料/日报 -> 价值萃取 -> Skill 草稿 -> 结构校验 -> eval/opt -> 正式入库 | 一次通过率、引用一致性 | SKILL.md、评估报告、索引同步 | 草稿直接进入正式区造成目录熵增 |
| 阶段汇报 | 项目识别 -> 用户场景 -> 功能/价值 -> 路线图 -> PPT/视频 | 事实可追溯率、价值可量化率 | 汇报文档、PPT、视频 | 把未实现能力包装成结果 |

## 7. 指标体系

当前没有发现真实经营数据接入，因此以下为指标体系和采集方案，不编造业务结果。

| 指标层 | 指标 | 定义 | 采集方式 |
|---|---|---|---|
| 北极星 | 工作流有效完成数 | 用户从业务信号进入并完成可复核输出的次数 | workflow_run 状态和报告生成记录 |
| 激活 | 目标到推荐路径时间 | 从用户输入目标到系统给出推荐链路的耗时 | 前端事件 + `/route-intent` 响应时间 |
| 输入质量 | 必需输入完整率 | 工作流 required_inputs 被满足的比例 | 上传/表单 schema 校验 |
| 证据质量 | 事实来源覆盖率 | 报告中每个结论是否绑定来源 | report evidence schema |
| 用户价值 | 行动项可执行率 | 输出动作是否具备 owner、动作、指标、时限 | 报告审查或后续执行记录 |
| 业务价值 | 决策周期缩短 | 选品、GTM、运营、供应链任务从触发到结论的时间变化 | 试点前后对比 |
| 商业价值 | 高风险动作拦截数 | 阻止证据不足的投放、备货或上新动作数量 | Go/Hold/No-Go 决策记录 |
| 战略价值 | Skill 复用率 | 同一 Skill 被多个工作流调用的频率 | workflow node usage |
| 数据价值 | 图谱一致性通过率 | master index、routing rules、graph docs 校验通过率 | `validate_graph_consistency.py` |
| 治理价值 | Skill 入库一次通过率 | 草稿 Skill 经验证后无需返工的比例 | eval/doctor 报告 |

## 8. 数据血缘核心链路

当前可确认的数据血缘为：

```text
skills/*/SKILL.md
-> layout/scripts/sync_skills.py
-> layout/skills_structure.csv
-> layout/scripts/sync_master_index.py
-> layout/skills_master_index.yaml
-> layout/routing_rules.yaml + skills/*_GRAPH.md
-> validate_graph_consistency.py
-> FastAPI SkillIndexService / RoutingRulesService / WorkflowService
-> /api/skills /api/workflows /api/routing-rules /api/route-intent
-> Next.js Skill Catalog / Workflow Planner / 首页信号路由
-> 阶段汇报、PPT、视频、后续 Skill 入库复盘
```

该链路说明项目的源数据不是前端文案，也不是单个截图，而是 `skills/` 与 `layout/` 的结构化资产。

## 9. 关键风险与解决方向

| 风险 | 是否真实风险 | 影响 | 解决方向 |
|---|---|---|---|
| 前端表达强于后端执行 | 是 | 用户可能误以为已具备完整自动执行能力 | UI 和文档明确“MVP 只读路由/输入收集/报告骨架”，后续补 `workflow_run` 和 `report` |
| 真实业务数据缺失 | 是 | 无法证明 ACOS、库存、转化等经营效果 | 先设计指标 schema 和样例数据合同，不编造结果 |
| Skill 图谱复杂但用户入口少 | 是 | 用户难以从业务问题进入正确链路 | 以业务信号作为第一入口，而不是 skill 列表 |
| 路由规则和 master index 可能漂移 | 已有治理手段 | 引用失效会破坏路由可信度 | 将三个 layout 校验命令纳入固定门禁 |
| 新安装工具产物污染根目录 | 是 | 违反仓库目录治理 | 工具目录不纳入业务交付，后续建议迁移到全局或清理本地安装产物 |

## 10. 本次五类图的设计意图

| 图 | 视觉目标 | 必须回答的问题 |
|---|---|---|
| 业务架构图 | 从用户和业务问题出发，展示项目四层能力 | 谁使用、解决什么、系统如何支撑 |
| 业务流程图 | 展示从信号到汇报/复盘的端到端闭环 | 用户下一步怎么走，哪里有证据门槛 |
| 数据流转图 | 展示数据如何从仓库资产进入 API 和 UI | 数据从哪里来，怎样被消费 |
| 指标体系图 | 展示不编造数据前提下的指标采集结构 | 如何衡量用户、业务、商业、战略和数据价值 |
| 数据血缘图 | 展示源文件、同步脚本、索引、路由、前端和产物关系 | 哪些是事实源，哪些是派生输出 |
