---
title: Cross-Border Growth OS 产品需求文档
doc_type: prd
module: cross-border-growth-os
topic: product-requirements
status: stable
created: 2026-06-01
updated: 2026-06-01
owner: self
source: human+ai
---

# Cross-Border Growth OS 产品需求文档

## 1. 产品定位

Cross-Border Growth OS 是面向跨境电商品牌团队的 AI 工作流中枢。

它不是一个通用数据看板，也不是 Skill 文件浏览器。它的核心价值是把仓库中已经结构化的跨境电商 Skills、业务图谱和路由规则，转化为可执行的业务工作流：从选品、需求验证、Listing/GTM、日常运营到供应链动作闭环。

## 2. 目标用户

| 用户角色 | 核心任务 | 当前痛点 | 产品价值 |
|---|---|---|---|
| 品牌负责人 | 判断新品方向和资源投入 | 信息分散，决策链不透明 | 汇总市场、竞品、VOC、供应链风险，给出 Go/No-Go 路径 |
| 选品经理 | 发现并验证 SKU 机会 | 工具数据多，但难形成动作 | 将 Sorftime/ASIN/VOC 输入编排为选品矩阵和 JTBD 验证 |
| Amazon 运营 | 优化 Listing、PPC、价格和竞品策略 | 分析与执行割裂 | 从销售/广告/竞品数据直接路由到优化动作 |
| 增长营销 | 做 GTM、内容和渠道外联 | ICP、语调、内容资产不连贯 | 以 GTM 策略驱动 ICP、品牌语调、内容套件和外联 |
| 供应链负责人 | 控制库存、物流和供应商风险 | 销售预测与供应能力未闭环 | 用销售复盘驱动库存预测，并反向约束供应商评估 |

## 3. 业务价值闭环

系统围绕四条核心链路组织，不以部门菜单组织。

### 3.1 选品决策链

输入：品类、ASIN 列表、Sorftime/CSV、VOC 样本、目标市场。

输出：机会评分、风险标签、Go/No-Go 建议、下一步验证任务。

关键 Skills：

- `da-amazon-sorftime-research`
- `cross-border-product-selection`
- `pp-product-research-matrix`
- `pp-jtbd-analyzer`
- `da-voc-sentiment-analyzer`
- `pp-competitor-intelligence`

### 3.2 上市增长链

输入：选品结论、ICP 假设、预算、渠道、上市时间。

输出：GTM 路线图、ICP 卡片、品牌语调、内容套件、外联任务。

关键 Skills：

- `gtm-gtm-strategy-planner`
- `gtm-icp-profiler`
- `bm-brand-voice-extractor`
- `bm-marketing-content-suite`
- `gtm-outreach-automation`
- `seo-geo-optimizer`

### 3.3 运营优化链

输入：订单 CSV、广告搜索词报告、Listing 信息、竞品 ASIN、价格数据。

输出：KPI 复盘、Listing 优化、PPC 动作、竞品风险、价格预警。

关键 Skills：

- `da-ecom-insights`
- `so-amazon-listing-optimizer`
- `so-amazon-ppc-analyzer`
- `so-amazon-competitor-monitor`
- `so-ecommerce-price-monitor`
- `ecom-platform-price-monitor`

### 3.4 供应链控制链

输入：销量历史、交期、供应商资料、物流单号、产品规格。

输出：补货点、安全库存、供应商风险评级、物流异常提示。

关键 Skills：

- `scm-inventory-forecaster`
- `scm-supplier-evaluator`
- `scm-logistics-optimizer`
- `scm-logistics-tracker`
- `da-ecom-insights`

## 4. MVP 范围

MVP 必须先证明“技能图谱可产品化”，不追求一次性接满所有平台 API。

### 4.1 必须包含

- 首页：解释业务价值、六域能力、四条核心工作流。
- Command Center：展示工作流入口、业务风险、推荐下一步。
- Skill Catalog：读取结构化索引，支持按业务域、技术类型、复杂度搜索。
- Workflow Builder：基于路由规则展示节点依赖和推荐链路。
- Run Workspace：用户选择目标、填写输入、上传 CSV，生成任务草稿。
- Report Studio：展示报告摘要、行动清单、下游推荐。

### 4.2 暂不包含

- 不直接实现 Amazon、Keepa、Reddit、YouTube、eBay 等外部平台完整 API。
- 不在 MVP 内做多租户计费、权限、团队协作。
- 不把每个 Skill 都变成实时可执行自动化；先完成路由、输入收集、报告 schema。

## 5. 核心交互

### 5.1 用户启动工作流

1. 用户选择目标：选品、上市、运营优化、供应链。
2. 系统展示推荐链路和必需输入。
3. 用户上传数据或填写上下文。
4. 系统创建 `workflow_run` 和多个 `job` 草稿。
5. 系统生成报告骨架和下一步行动清单。

### 5.2 用户浏览 Skill Catalog

1. 用户按业务域或关键词检索。
2. 系统展示 Skill 卡片：能力、输入、输出、复杂度、关联 Skill。
3. 用户可将某个 Skill 加入当前工作流。
4. 系统提示依赖和缺失输入。

### 5.3 用户查看报告

1. 报告以“结论优先”展示：机会、风险、动作。
2. 每条动作绑定来源 Skill 和下游推荐。
3. 用户可继续启动下游工作流。

## 6. 信息架构

| 页面 | 目的 | 核心模块 |
|---|---|---|
| `/` | 产品叙事与转化 | Hero、业务闭环、六域能力、案例链路 |
| `/app` | 指挥舱 | 风险雷达、推荐工作流、近期任务 |
| `/app/workflows` | 工作流编排 | 四条主链路、节点依赖、输入要求 |
| `/app/skills` | Skill Catalog | 搜索、筛选、卡片、详情 |
| `/app/run` | 执行工作台 | 目标选择、输入表单、上传、任务草稿 |
| `/app/reports/:id` | 报告中心 | 摘要、证据、动作、下游推荐 |

## 7. 成功指标

MVP 不以注册量作为第一指标，以工作流完成质量作为第一指标。

| 指标 | 目标 |
|---|---|
| 用户从目标到推荐链路的时间 | 小于 60 秒 |
| Skill Catalog 检索到可用 Skill 的成功率 | 大于 95% |
| 工作流输入缺失提示准确率 | 大于 90% |
| 报告动作项可执行率 | 大于 80% |
| 四条主链路端到端演示覆盖 | 100% |

## 8. 数据来源

MVP 使用仓库现有结构化资产作为可信来源：

- `layout/skills_structure.csv`
- `layout/skills_master_index.yaml`
- `layout/routing_rules.yaml`
- `skills/CBEC_CROSS_BORDER_SKILLS_GRAPH.md`

这些文件是产品能力编排的源数据，不重新维护一套平行配置。
