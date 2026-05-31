---
title: Hermes Skill Arsenal Legacy Guide
doc_type: knowledge
module: skill-arsenal
topic: hermes-maternal-ecommerce
status: archived
created: 2026-04-28
updated: 2026-05-31
owner: self
source: human+ai
version: 1.0.0
description: 基于现有 40+ Skills 的三维业务场景映射，为母婴跨境电商行业的数据科学家 + AI产品经理提供完整的技能调用指南。
---

# 三维 Skill 应用分类总览

> 归档说明：本文是 Hermes 旧 Skill 生态的能力映射，包含大量不属于当前 `skills/` 活跃目录的外部 Skill 名称。保留用于历史参考，不作为当前仓库的正式 Skill 调用指南。

```
                    ┌─────────────────────────────────────┐
                    │         业务场景 (Business)          │
                    │    母婴跨境电商 (Maternal & Infant)  │
                    │   选品 → 采购 → 上架 → 运营 → 分析   │
                    └──────────────┬──────────────────────┘
                                   │
         ┌─────────────────────────┼─────────────────────────┐
         │                         │                         │
         ▼                         ▼                         ▼
┌─────────────────┐    ┌─────────────────────┐    ┌─────────────────────┐
│   数据科学家     │    │     AI产品专家       │    │    业务运营专家     │
│ (Data Scientist)│    │  (AI Product Lead)  │    │  (Business Ops)    │
│                 │    │                     │    │                     │
│ • 数据采集清洗   │    │ • Agent系统设计      │    │ • 市场进入策略      │
│ • 统计分析建模   │    │ • 产品定义PRD        │    │ • 定价策略          │
│ • 可视化报告    │    │ • 评估框架搭建       │    │ • 用户反馈分析      │
│ • A/B测试      │    │ • 商业变现设计       │    │ • 竞品监控          │
│ • 预测预警      │    │ • 技术选型决策       │    │ • 供应链优化        │
└─────────────────┘    └─────────────────────┘    └─────────────────────┘
```

---

# 第一维：业务场景线 — 母婴跨境电商全链路

## 1.1 选品与采购 (Sourcing)

| 阶段 | 核心问题 | 推荐 Skill | 触发场景 |
|------|---------|----------|---------|
| **供应商发现** | 在1688找靠谱母婴供应商 | `1688-sourcing-agent` | "帮我在1688找婴儿辅食碗供应商" |
| **认证核查** | 验证EN71/ASTM/CPC/CCC认证 | `china-toys-sourcing` | "审核这个玩具工厂的安全认证" |
| **OZON选品** | 俄罗斯市场母婴产品机会 | `ozon-product-selection` | "OZON上婴儿推车竞争格局如何" |
| ** dropshipping** | 轻资产测试母婴新品 | `dropshipping-product-research` | "找宠物配件niche的dropshipping产品" |

**数据科学家介入点**：
- 用 `ecommerce-data-analyst` 分析历史采购数据，识别高毛利品类
- 用 `competitor-price-analysis` 量化竞品价格带，指导采购议价

**AI产品专家介入点**：
- 用 `ai-product-manager` 设计"智能选品助手"PRD
- 用 `agent-design-patterns` 实现 ReAct 选品Agent（搜索→评估→决策）

---

## 1.2 市场进入与扩张 (Market Entry)

| 阶段 | 核心问题 | 推荐 Skill | 触发场景 |
|------|---------|----------|---------|
| **市场评分** | 该进哪个国家？ | `cross-border-ecommerce` | "我想从中国市场扩张到欧美" |
| **合规准备** | VAT/IOSS/销售税怎么搞？ | `cross-border-ecommerce` | "欧盟VAT注册流程是什么" |
| **物流选型** | FBA vs 3PL vs 直发？ | `cross-border-ecommerce` | "比较5种物流模式的成本和时效" |
| **TikTok跨境** | 内容电商怎么玩？ | `tiktok-shop-cross-border` | "TikTok Shop母婴产品内容策略" |

**数据科学家介入点**：
- 用 `ecommerce-data-analyst` 做市场潜力量化模型（TAM/SAM/SOM）
- 用 `cross-border-ecommerce` 的8维度评分矩阵做数据驱动的市场排序

**AI产品专家介入点**：
- 用 `ai-business-strategy` 设计市场进入的定价和GTM策略
- 用 `multi-agent-orchestration` 编排"市场研究Agent + 合规Agent + 物流Agent"

---

## 1.3 定价与竞争 (Pricing & Competition)

| 阶段 | 核心问题 | 推荐 Skill | 触发场景 |
|------|---------|----------|---------|
| **竞品监控** | 竞品在卖多少钱？ | `competitor-price-analysis` | "分析Amazon婴儿监视器价格格局" |
| **动态定价** | 我的价格该调吗？ | `competitor-price-analysis` | "设计动态定价策略" |
| **促销规划** | 双11/黑五怎么定价？ | `competitor-price-analysis` | "分析竞品促销节奏" |
| **利润测算** | 这个价有钱赚吗？ | `cross-border-ecommerce` | "计算landed cost和margin impact" |

**数据科学家介入点**：
- 用 `ecommerce-data-analyst` 做价格弹性分析（price elasticity）
- 用 `competitor-price-analysis` 的定价缺口识别，输出数据驱动的定价建议

**AI产品专家介入点**：
- 用 `ai-product-manager` 设计"智能定价引擎"PRD
- 用 `llm-agent-evaluation` 建立定价策略的A/B测试框架

---

## 1.4 用户反馈与产品优化 (Feedback Loop)

| 阶段 | 核心问题 | 推荐 Skill | 触发场景 |
|------|---------|----------|---------|
| **评论分析** | 用户在抱怨什么？ | `customer-feedback-analysis` | "分析500条婴儿背带差评" |
| **产品改进** | 痛点优先级怎么排？ | `product-review-analysis` | "从评论中提取产品改进点" |
| **安全预警** | 有安全相关投诉吗？ | `product-review-analysis` | "监控安全关键词：窒息、过敏、断裂" |
| **情感趋势** | 口碑在变好还是变差？ | `customer-feedback-analysis` | "追踪季度情感趋势变化" |

**数据科学家介入点**：
- 用 `ecommerce-data-analyst` 做评论情感的时间序列分析
- 用 `product-review-analysis` 的安全关键词标记，建立实时监控告警

**AI产品专家介入点**：
- 用 `agent-design-patterns` 的 Reflection Loop 实现"生成回复→自我审核→改进"
- 用 `llm-agent-evaluation` 评估情感分析模型的准确率

---

## 1.5 个性化与留存 (Personalization & Retention)

| 阶段 | 核心问题 | 推荐 Skill | 触发场景 |
|------|---------|----------|---------|
| **客户分群** | 我的用户有哪些类型？ | `ecommerce-personalization` | "设计RFM客户分群" |
| **推荐策略** | 怎么推荐相关产品？ | `ecommerce-personalization` | "搭建产品推荐引擎策略" |
| **邮件营销** | 怎么发个性化邮件？ | `ecommerce-personalization` | "按客户分群设计邮件策略" |
| **复购激活** | 流失用户怎么召回？ | `ecommerce-personalization` | "设计复购提醒和召回策略" |

**数据科学家介入点**：
- 用 `ecommerce-data-analyst` 做RFM分析和 cohort 留存分析
- 用 `ecommerce-personalization` 的A/B测试框架验证推荐效果

**AI产品专家介入点**：
- 用 `ai-product-manager` 设计"智能推荐系统"PRD
- 用 `multi-agent-orchestration` 编排"召回Agent + 排序Agent + 解释Agent"

---

# 第二维：数据科学家工作流

## 2.1 数据采集与清洗 (Data Engineering)

| 任务 | 推荐 Skill | 具体能力 |
|------|----------|---------|
| **数据库查询** | `ecommerce-data-analyst` | SQL查询、复杂JOIN、窗口函数 |
| **Excel/CSV处理** | `ecommerce-data-analyst` | 数据清洗、格式转换、缺失值处理 |
| **API数据采集** | `ecommerce-data-analyst` | 从TikTok/Amazon/Shopify导出数据 |
| **数据验证** | `data-fidelity-audit` | 追溯脏数据源、修复数据质量问题 |

**业务结合点**：
- 清洗后的数据直接输入 `customer-feedback-analysis` 做情感分析
- 清洗后的交易数据输入 `ecommerce-personalization` 做RFM分群

---

## 2.2 探索性分析 (EDA)

| 任务 | 推荐 Skill | 具体能力 |
|------|----------|---------|
| **描述统计** | `ecommerce-data-analyst` | 均值、中位数、分布、异常值 |
| **趋势分析** | `ecommerce-data-analyst` | 时间序列分解、同比环比、季节性 |
| **相关性分析** | `ecommerce-data-analyst` | 相关系数、散点图矩阵 |
| **可视化** | `ecommerce-data-analyst` | Matplotlib/Seaborn/Plotly图表 |

**业务结合点**：
- EDA发现的价格趋势 → 输入 `competitor-price-analysis` 制定定价策略
- EDA发现的季节性模式 → 输入 `cross-border-ecommerce` 规划库存

---

## 2.3 统计建模与预测 (Modeling)

| 任务 | 推荐 Skill | 具体能力 |
|------|----------|---------|
| **销售预测** | `ecommerce-data-analyst` | 时间序列预测（ARIMA/Prophet） |
| **需求预测** | `ecommerce-data-analyst` | 库存优化模型 |
| **客户流失预警** | `ecommerce-data-analyst` | 分类模型、特征重要性 |
| **A/B测试分析** | `ecommerce-data-analyst` | 假设检验、置信区间、样本量计算 |

**业务结合点**：
- 销售预测 → 输入 `cross-border-ecommerce` 的扩张节奏规划
- 流失预警 → 输入 `ecommerce-personalization` 的召回策略

---

## 2.4 报告与可视化 (Reporting)

| 任务 | 推荐 Skill | 具体能力 |
|------|----------|---------|
| **自动化周报** | `ecommerce-data-analyst` | 模板化报告生成 |
| **Dashboard设计** | `ecommerce-data-analyst` | 指标选择、布局设计 |
| **Executive Summary** | `ecommerce-data-analyst` | 高层汇报格式 |
| **Jupyter分析** | `jupyter-live-kernel` | 交互式探索、迭代分析 |

**业务结合点**：
- 周报中的竞品价格变动 → 触发 `competitor-price-analysis` 深度分析
- Dashboard中的异常指标 → 触发 `product-review-analysis` 根因调查

---

# 第三维：AI产品专家工作流

## 3.1 产品定义与规划 (Product Definition)

| 任务 | 推荐 Skill | 具体能力 |
|------|----------|---------|
| **PRD撰写** | `ai-product-manager` | 问题陈述→假设→成功指标→AI边界 |
| **用户研究** | `ai-product-manager` | JTBD访谈、原型测试、预期管理 |
| **优先级排序** | `ai-product-manager` | RICE框架、MoSCoW、ICE |
| **路线图规划** | `ai-product-manager` | Now/Next/Later三层路线图 |

**业务结合点**：
- "智能客服Agent" PRD → 用 `agent-design-patterns` 选型ReAct架构
- "选品助手" PRD → 用 `multi-agent-orchestration` 设计Agent协作链

---

## 3.2 Agent系统架构设计 (System Architecture)

| 任务 | 推荐 Skill | 具体能力 |
|------|----------|---------|
| **工作流设计** | `langgraph-fundamentals` | StateGraph、Nodes/Edges、条件路由 |
| **编排模式选择** | `multi-agent-orchestration` | 顺序/并行/层级/共识 |
| **Agent角色定义** | `agent-design-patterns` | ReAct/Plan-and-Execute/Reflection |
| **状态管理** | `langgraph-fundamentals` | Reducer设计、Checkpoint策略 |
| **Human-in-the-Loop** | `langgraph-fundamentals` | 中断点设计、审批流程 |

**业务结合点**：
- 客服Agent架构 → 结合 `customer-feedback-analysis` 的痛点数据设计意图分类
- 定价Agent架构 → 结合 `competitor-price-analysis` 的竞品数据设计监控节点

---

## 3.3 技术实现与工程 (Implementation)

| 任务 | 推荐 Skill | 具体能力 |
|------|----------|---------|
| **LangGraph编码** | `langgraph-fundamentals` | 完整编码规范、Streaming、编译 |
| **多Agent协作** | `multi-agent-orchestration` | 通信协议、任务分配、结果聚合 |
| **外部服务集成** | `external-service-degradation` | Postgres/Supabase/向量DB的优雅降级 |
| **Pipeline测试** | `langgraph-pipeline-testing` | E2E测试、中断恢复、分支覆盖 |
| **质量保障** | `quality-degradation-pipeline-e2e` | 三级质量mock、自动化验证 |

**业务结合点**：
- 客服Agent实现 → 结合 `product-review-analysis` 的评论数据做知识库
- 推荐Agent实现 → 结合 `ecommerce-personalization` 的分群策略做召回

---

## 3.4 评估与优化 (Evaluation)

| 任务 | 推荐 Skill | 具体能力 |
|------|----------|---------|
| **离线评估** | `llm-agent-evaluation` | BLEU/ROUGE/BERTScore基准测试 |
| **在线A/B测试** | `llm-agent-evaluation` | 流量分配、MDE计算、统计显著性 |
| **Agent行为测试** | `llm-agent-evaluation` | 任务完成率、工具调用准确率、恢复率 |
| **持续监控** | `llm-agent-evaluation` | 漂移检测、性能退化告警、成本监控 |
| **数据保真审计** | `data-fidelity-audit` | 脏数据追溯、质量修复、降级防护 |

**业务结合点**：
- 客服Agent评估 → 结合 `customer-feedback-analysis` 的用户满意度数据
- 推荐Agent评估 → 结合 `ecommerce-personalization` 的转化率数据

---

## 3.5 商业变现与增长 (Monetization)

| 任务 | 推荐 Skill | 具体能力 |
|------|----------|---------|
| **定价策略** | `ai-business-strategy` | Token计费/席位费/结果费/混合模式 |
| **Unit Economics** | `ai-business-strategy` | LTV/CAC/Payback Period计算 |
| **GTM策略** | `ai-business-strategy` | PLG/Sales-Led/Community-Led选择 |
| **竞争定位** | `ai-business-strategy` | 模型能力/数据壁垒/UX/生态锁定 |
| **变现路径** | `ai-business-strategy` | MVP→Monetization→Scale→Platform四阶段 |

**业务结合点**：
- "智能定价引擎"变现 → 结合 `competitor-price-analysis` 的竞品数据证明价值
- "选品助手"变现 → 结合 `1688-sourcing-agent` 的供应链数据做差异化

---

# 交叉场景：三维协同作战

## 场景1：新品上市全流程

```
Phase 1: 选品 (数据科学家 + AI产品专家)
  → ecommerce-data-analyst: 分析历史数据找高潜品类
  → ozon-product-selection / 1688-sourcing-agent: 验证供应链
  → ai-product-manager: 写"智能选品助手"PRD

Phase 2: 市场进入 (业务运营 + AI产品专家)
  → cross-border-ecommerce: 评分目标市场、规划物流税务
  → ai-business-strategy: 设计定价和GTM策略
  → competitor-price-analysis: 确定价格带和定位

Phase 3: 上架运营 (业务运营 + 数据科学家)
  → tiktok-shop-cross-border: 内容策略和KOL合作
  → ecommerce-personalization: 客户分群和推荐策略
  → ecommerce-data-analyst: 监控首日数据、快速迭代

Phase 4: 反馈优化 (三维全员)
  → customer-feedback-analysis: 收集用户反馈
  → product-review-analysis: 深度分析痛点
  → llm-agent-evaluation: 评估AI功能效果
  → ai-product-manager: 规划下一版迭代
```

## 场景2：智能客服Agent从0到1

```
Step 1: 需求定义 (AI产品专家)
  → ai-product-manager: PRD — 多轮对话、订单查询、退换货、情绪安抚
  → customer-feedback-analysis: 分析现有客服痛点数据

Step 2: 架构设计 (AI产品专家)
  → agent-design-patterns: 选型ReAct + Reflection Loop
  → langgraph-fundamentals: 设计StateGraph（意图分类→知识检索→回复生成→质检）
  → multi-agent-orchestration: 编排4个Agent协作

Step 3: 数据准备 (数据科学家)
  → ecommerce-data-analyst: 清洗历史客服对话数据
  → product-review-analysis: 提取FAQ和常见痛点

Step 4: 实现开发 (AI产品专家)
  → langgraph-fundamentals: 编码实现
  → external-service-degradation: 集成知识库和订单系统
  → langgraph-pipeline-testing: E2E测试

Step 5: 评估上线 (数据科学家 + AI产品专家)
  → llm-agent-evaluation: 离线准确率 + 在线A/B测试
  → data-fidelity-audit: 数据质量监控
  → ai-business-strategy: 计算客服Agent的ROI（人力成本节省）
```

## 场景3：竞品监控预警系统

```
Step 1: 系统设计 (AI产品专家)
  → ai-product-manager: PRD — 实时监控竞品价格/库存/评论
  → multi-agent-orchestration: 设计监控Agent链

Step 2: 数据采集 (数据科学家)
  → ecommerce-data-analyst: 设计数据采集 pipeline
  → data-fidelity-audit: 确保数据质量

Step 3: 分析预警 (数据科学家 + 业务运营)
  → competitor-price-analysis: 价格变动分析
  → product-review-analysis: 竞品口碑监控
  → ecommerce-data-analyst: 异常检测算法

Step 4: 策略响应 (业务运营 + AI产品专家)
  → cross-border-ecommerce: 调整定价和促销
  → ai-business-strategy: 评估反击策略的ROI
```

---

# Skill 快速检索表

## 按业务场景检索

| 业务场景 | 核心Skills |
|---------|---------|
| 选品采购 | `1688-sourcing-agent`, `china-toys-sourcing`, `ozon-product-selection`, `dropshipping-product-research` |
| 市场进入 | `cross-border-ecommerce`, `tiktok-shop-cross-border` |
| 定价竞争 | `competitor-price-analysis` |
| 用户反馈 | `customer-feedback-analysis`, `product-review-analysis` |
| 个性化留存 | `ecommerce-personalization` |
| 数据分析 | `ecommerce-data-analyst`, `jupyter-live-kernel` |
| Agent产品设计 | `ai-product-manager`, `agent-design-patterns` |
| Agent工程实现 | `langgraph-fundamentals`, `multi-agent-orchestration` |
| Agent评估优化 | `llm-agent-evaluation`, `data-fidelity-audit` |
| 商业变现 | `ai-business-strategy` |
| 工作流编排 | `nexus-orchestrator` |

## 按角色检索

| 角色 | 核心Skills |
|-----|---------|
| **数据科学家** | `ecommerce-data-analyst`, `jupyter-live-kernel`, `data-fidelity-audit`, `quality-degradation-pipeline-e2e` |
| **AI产品经理** | `ai-product-manager`, `ai-business-strategy`, `agent-design-patterns`, `llm-agent-evaluation` |
| **AI工程师** | `langgraph-fundamentals`, `multi-agent-orchestration`, `external-service-degradation`, `langgraph-pipeline-testing` |
| **业务运营** | `cross-border-ecommerce`, `competitor-price-analysis`, `customer-feedback-analysis`, `ecommerce-personalization` |
| **采购供应链** | `1688-sourcing-agent`, `china-toys-sourcing`, `ozon-product-selection` |

---

# 使用建议

## 日常节奏

| 频率 | 动作 | 推荐Skill组合 |
|-----|------|--------------|
| **每日** | 数据监控 | `ecommerce-data-analyst` + `product-review-analysis` |
| **每周** | 竞品扫描 | `competitor-price-analysis` + `customer-feedback-analysis` |
| **每月** | 策略复盘 | `ai-product-manager` + `ai-business-strategy` |
| **每季** | 市场评估 | `cross-border-ecommerce` + `ozon-product-selection` |
| **按需** | Agent迭代 | `langgraph-fundamentals` + `llm-agent-evaluation` |

## 新人上手路径

```
Week 1: 业务理解
  → cross-border-ecommerce（了解跨境电商全貌）
  → ecommerce-data-analyst（熟悉数据基础）

Week 2: 工具掌握
  → customer-feedback-analysis（学会分析用户声音）
  → competitor-price-analysis（学会监控竞品）

Week 3: Agent入门
  → agent-design-patterns（理解Agent设计模式）
  → langgraph-fundamentals（学会基础编码）

Week 4: 产品思维
  → ai-product-manager（学会写PRD）
  → ai-business-strategy（学会算经济账）

Month 2+: 实战迭代
  → 选一个真实业务场景，用nexus-orchestrator编排多个Skill协作
  → 用llm-agent-evaluation建立评估体系
  → 持续优化，形成闭环
```

---

# 附录：全部Skill清单

## ecommerce（8个）
- `1688-sourcing-agent`
- `china-toys-sourcing`
- `competitor-price-analysis`
- `cross-border-ecommerce`
- `customer-feedback-analysis`
- `ecommerce-personalization`
- `ozon-product-selection`
- `product-review-analysis`
- `tiktok-shop-cross-border`

## data-science（2个）
- `ecommerce-data-analyst`
- `jupyter-live-kernel`

## software-development（26个，含AI/ML相关）
- `agent-design-patterns`
- `langgraph-fundamentals`
- `llm-agent-evaluation`
- `multi-agent-orchestration`
- `langgraph-pipeline-testing`
- `external-service-degradation`
- `data-fidelity-audit`
- `quality-degradation-pipeline-e2e`
- 以及其他18个pipeline/工程相关Skill

## productivity（11个）
- `ai-business-strategy`
- `ai-product-manager`
- `nexus-orchestrator`
- 以及其他8个工具/管理Skill

---

*文档版本: 1.0.0 | 创建: 2026-04-28 | 维护者: Hermes*
*基于开源社区 Skill 生态 + 母婴跨境电商行业深度定制*
