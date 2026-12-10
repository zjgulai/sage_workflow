# CBEC Cross-Border E-Commerce Skills Graph

> 本文档描述了 26 个跨境电商核心 Skills 之间的业务关联关系和数据流向。
> 覆盖六大领域：销售运营、数据洞察、产品企划、品牌营销、供应链管理、GTM推广
> 用于构建 Skills Graph，支持智能路由和链路推荐。
> 
> Version: 1.0.0  
> Updated: 2026-06-01
> Author: lute-skills-creator

---

## 1. Skills 清单

| 代号 | Skill 名称 | 职责定位 | 所属域 | 复杂度 | 评分 |
|------|-----------|---------|--------|--------|------|
| SAL | so-amazon-listing-optimizer | Amazon Listing优化专家 | 销售运营 | standard | 82 |
| SCM | so-amazon-competitor-monitor | Amazon竞品活动监控 | 销售运营 | standard | 82 |
| SPA | so-amazon-ppc-analyzer | Amazon PPC广告分析 | 销售运营 | standard | 84 |
| SEP | so-ecommerce-price-monitor | 跨平台价格监控 | 销售运营 | minimal | 79 |
| SMG | so-multi-platform-listing-generator | 多平台Listing生成 | 销售运营 | standard | 80 |
| DAS | da-amazon-sorftime-research | Amazon Sorftime选品分析 | 数据洞察 | complex | 88 |
| DCE | da-ecom-insights | 电商数据复盘专家 | 数据洞察 | complex | 87 |
| DML | da-ecommerce-ml-modeling-advisor | 电商ML建模方案顾问 | 数据洞察 | complex | 93 |
| DSS | da-social-sentiment-tracker | 社媒舆情追踪 | 数据洞察 | standard | 89 |
| DVA | da-voc-sentiment-analyzer | VOC评价情感分析 | 数据洞察 | standard | 88 |
| DSP | voc-single-post-intelligence-mining | 单帖情报挖掘 | 数据洞察 | complex | — |
| CMR | company-research | 公司级研究与尽调 | 产品企划 | complex | 91 |
| CPS | cross-border-product-selection | SKU级详情页选品数据采集 | 产品企划 | complex | 92 |
| PCI | pp-competitor-intelligence | 竞品情报收集 | 产品企划 | standard | 80 |
| PJA | pp-jtbd-analyzer | JTBD需求分析 | 产品企划 | complex | 88 |
| PRM | pp-product-research-matrix | 选品矩阵分析 | 产品企划 | complex | 88 |
| BVE | bm-brand-voice-extractor | 品牌语调提取 | 品牌营销 | standard | 86 |
| BMC | bm-marketing-content-suite | 营销内容套件 | 品牌营销 | standard | 85 |
| BSG | seo-geo-optimizer | GEO/AI搜索优化 | 品牌营销 | complex | 87 |
| BVA | bm-viral-video-analyzer | 病毒视频分析 | 品牌营销 | standard | 84 |
| SIF | scm-inventory-forecaster | 库存预测专家 | 供应链 | standard | 83 |
| SLT | scm-logistics-tracker | 物流追踪 | 供应链 | minimal | 78 |
| SSE | scm-supplier-evaluator | 供应商评估 | 供应链 | standard | 82 |
| GSP | gtm-gtm-strategy-planner | GTM策略规划 | GTM推广 | complex | 87 |
| GIP | gtm-icp-profiler | 客户画像定义 | GTM推广 | standard | 86 |
| GOA | gtm-outreach-automation | 外联自动化 | GTM推广 | standard | 83 |

---

## 2. 六域业务架构图

```
┌─────────────────────────────────────────────────────────────────────────────────┐
│                      CBEC 跨境电商 Skills 业务架构                                 │
│                         六域协同 · 数据驱动 · 智能路由                              │
└─────────────────────────────────────────────────────────────────────────────────┘

                              ┌──────────────────┐
                              │   数据洞察 (DA)   │
                              │  ┌────────────┐  │
                              │  │ DAS · DCE  │  │
                              │  │ DML · DSS  │  │
                              │  │ DVA · DSP  │  │
                              │  └────────────┘  │
                              └────────┬─────────┘
                                       │
                    ┌──────────────────┼──────────────────┐
                    │                  │                  │
                    ▼                  ▼                  ▼
         ┌─────────────────┐  ┌─────────────────┐  ┌─────────────────┐
         │  产品企划 (PP)   │  │  GTM推广 (GTM)  │  │  品牌营销 (BM)  │
         │  ┌───────────┐  │  │  ┌───────────┐  │  │  ┌───────────┐  │
         │  │ CPS · CMR │  │  │  │ GSP · GIP │  │  │  │ BVE · BMC │  │
         │  │ PCI · PJA │  │  │  │    GOA    │  │  │  │ BSG · BVA │  │
         │  │    PRM    │  │  │  │           │  │  │  │           │  │
         │  └───────────┘  │  │  └───────────┘  │  │  └───────────┘  │
         └────────┬────────┘  └────────┬────────┘  └────────┬────────┘
                  │                    │                    │
                  └────────────────────┼────────────────────┘
                                       │
                    ┌──────────────────┼──────────────────┐
                    │                  │                  │
                    ▼                  ▼                  ▼
         ┌─────────────────┐  ┌─────────────────┐  ┌─────────────────┐
         │  销售运营 (SO)   │  │  供应链 (SCM)   │  │   外部系统      │
         │  ┌───────────┐  │  │  ┌───────────┐  │  │  Amazon API   │
         │  │ SAL · SCM │  │  │  │ SIF · SLT │  │  │  Sorftime     │
         │  │ SPA · SEP │  │  │  │    SSE    │  │  │  社媒平台      │
         │  │    SMG    │  │  │  └───────────┘  │  │  物流商       │
         │  └───────────┘  │  └─────────────────┘  └─────────────────┘
         └─────────────────┘
```

---

## 3. 核心工作流

### 3.1 选品工作流 (Product Selection Workflow)

```
┌──────────────────────────────────────────────────────────────────────────────┐
│                           选品工作流 (Product Selection)                       │
├──────────────────────────────────────────────────────────────────────────────┤
│                                                                              │
│   市场数据          SKU采集          选品决策          需求验证              │
│      │                 │                 │               │                  │
│      ▼                 ▼                 ▼               ▼                  │
│  ┌───────┐       ┌─────────┐       ┌──────────┐    ┌──────────┐            │
│  │  DAS  │       │   CPS   │──────→│   PRM    │───→│   PJA    │            │
│  │Sorftime│      │SKU详情页 │      │选品矩阵  │    │ JTBD分析 │            │
│  │ 数据   │      │硬校验CSV│      │多维度评分│    │需求验证  │            │
│  └───┬───┘       └────┬────┘       └────┬─────┘    └────┬─────┘            │
│      │                │                  │               │                  │
│      └────────────────┴──────────────────┴───────────────┘                  │
│                         │                                                   │
│                         ▼                                                   │
│                  ┌─────────────┐                                            │
│                  │    决策     │                                            │
│                  │ 进入/放弃/  │                                            │
│                  │ 差异化方向  │                                            │
│                  └─────────────┘                                            │
│                                                                              │
│  依赖关系:                                                                   │
│  • PRM ←(soft)─ DAS (Sorftime数据支撑选品)                                  │
│  • PRM ←(soft)─ CPS (SKU级详情页数据支撑选品矩阵)                           │
│  • PJA ←(soft)─ DVA (评价数据用于JTBD)                                      │
│  • PJA ←(parallel)─ PCI (需求+竞争分析并行)                                  │
│                                                                              │
└──────────────────────────────────────────────────────────────────────────────┘
```

**工作流触发条件**: 
- 用户提到 "选品分析"、"市场研究"、"产品机会" 或 "Sorftime数据分析"
- 用户提到 "ASIN列表采集"、"SKU级CSV"、"详情页变体" 或 "图片URL校验"

**下游路由**:
- 选品通过 → 进入 [GTM策略规划](#32-上市工作流)
- 需要验证 → 进入 [JTBD需求分析](#)

---

### 3.2 上市工作流 (Go-to-Market Workflow)

```
┌──────────────────────────────────────────────────────────────────────────────┐
│                         上市工作流 (Go-to-Market)                             │
├──────────────────────────────────────────────────────────────────────────────┤
│                                                                              │
│   选品结果          策略规划          客户画像          品牌定位              │
│      │                 │                 │               │                  │
│      ▼                 ▼                 ▼               ▼                  │
│  ┌───────┐       ┌─────────┐       ┌──────────┐    ┌──────────┐            │
│  │  PRM  │──────→│   GSP   │──────→│   GIP    │───→│   BVE    │            │
│  │选品方向│      │上市策略  │      │ ICP画像  │    │品牌语调  │            │
│  └───────┘       └────┬────┘       └────┬─────┘    └────┬─────┘            │
│                       │                  │               │                  │
│                       └──────────────────┼───────────────┘                  │
│                                          │                                  │
│                       ┌──────────────────┼──────────────────┐               │
│                       │                  │                  │               │
│                       ▼                  ▼                  ▼               │
│                ┌───────────┐     ┌───────────┐     ┌───────────┐           │
│                │    BMC    │     │    BVA    │     │    BSG    │           │
│                │ 内容套件   │     │ 视频分析   │     │ SEO/GEO   │           │
│                │ 多平台内容 │     │ 病毒视频   │     │ 搜索优化   │           │
│                └─────┬─────┘     └─────┬─────┘     └───────────┘           │
│                      │                 │                                     │
│                      └─────────────────┘                                     │
│                                │                                             │
│                                ▼                                             │
│                         ┌─────────────┐                                      │
│                         │    GOA      │                                      │
│                         │ 外联自动化   │                                      │
│                         │ KOL/渠道合作 │                                      │
│                         └─────────────┘                                      │
│                                                                              │
│  依赖关系:                                                                   │
│  • GSP ←(soft)─ PRM (选品数据支撑上市策略)                                  │
│  • GSP ←(soft)─ GIP (画像支撑策略)                                          │
│  • BVE ←(soft)─ GIP (画像用于语调匹配)                                      │
│  • BMC ←(soft)─ BVE + DSS + GSP (语调+舆情+策略)                            │
│  • GOA ←(soft)─ GIP + BMC + GSP (画像+内容+策略)                            │
│                                                                              │
└──────────────────────────────────────────────────────────────────────────────┘
```

**工作流触发条件**:
- 用户提到 "产品上市"、"GTM策略"、"发布计划" 或 "市场进入"

---

### 3.3 日常运营工作流 (Daily Operations Workflow)

```
┌──────────────────────────────────────────────────────────────────────────────┐
│                        日常运营工作流 (Daily Operations)                       │
├──────────────────────────────────────────────────────────────────────────────┤
│                                                                              │
│  ┌────────────────────────────────────────────────────────────────────────┐ │
│  │                        数据复盘层 (Analytics)                           │ │
│  │  ┌─────────┐    ┌─────────┐    ┌─────────┐    ┌─────────┐             │ │
│  │  │   DCE   │    │   SPA   │    │   SCM   │    │   SEP   │             │ │
│  │  │销售复盘  │    │广告分析  │    │竞品监控  │    │价格监控  │             │ │
│  │  │GMV/KPI  │    │ACoS优化  │    │活动跟踪  │    │跨平台比价 │             │ │
│  │  └────┬────┘    └────┬────┘    └────┬────┘    └─────────┘             │ │
│  │       │              │              │                                   │ │
│  │       └──────────────┼──────────────┘                                   │ │
│  │                      │                                                   │ │
│  │                      ▼                                                   │ │
│  │              ┌─────────────┐                                             │ │
│  │              │   问题诊断   │                                             │ │
│  │              │ CTR/CVR低?  │                                             │ │
│  │              │ ACoS过高?   │                                             │ │
│  │              │ 竞品降价?   │                                             │ │
│  │              └──────┬──────┘                                             │ │
│  └─────────────────────┼────────────────────────────────────────────────────┘ │
│                        │                                                     │
│                        ▼                                                     │
│  ┌────────────────────────────────────────────────────────────────────────┐ │
│  │                        优化执行层 (Optimization)                        │ │
│  │                                                                        │ │
│  │   ┌─────────────────┐    ┌─────────────────┐    ┌─────────────────┐   │ │
│  │   │    Listing优化   │    │    广告优化      │    │    定价调整      │   │ │
│  │   │   ┌─────────┐   │    │   ┌─────────┐   │    │   ┌─────────┐   │   │ │
│  │   │   │   SAL   │   │    │   │   SPA   │   │    │   │   SEP   │   │   │ │
│  │   │   │A9优化   │   │    │   │否定词   │   │    │   │定价建议 │   │   │ │
│  │   │   │卖点提炼 │   │    │   │竞价调整 │   │    │   │跟进策略 │   │   │ │
│  │   │   └─────────┘   │    │   └─────────┘   │    │   └─────────┘   │   │ │
│  │   └─────────────────┘    └─────────────────┘    └─────────────────┘   │ │
│  │                                                                        │ │
│  └────────────────────────────────────────────────────────────────────────┘ │
│                                                                              │
│  依赖关系:                                                                   │
│  • SPA ←(soft)─ DCE (销售数据支撑广告优化)                                  │
│  • SPA ←(soft)─ SAL (Listing质量影响广告)                                   │
│  • SAL ←(soft)─ DVA + PCI (评价痛点+竞品情报用于Listing)                    │
│  • SCM ←(soft)─ SEP (价格数据用于竞品监控)                                  │
│                                                                              │
└──────────────────────────────────────────────────────────────────────────────┘
```

**工作流触发条件**:
- 用户提到 "销售复盘"、"周报"、"竞品降价"、"ACoS优化" 或 "Listing优化"

---

### 3.4 供应链工作流 (Supply Chain Workflow)

```
┌──────────────────────────────────────────────────────────────────────────────┐
│                       供应链工作流 (Supply Chain)                              │
├──────────────────────────────────────────────────────────────────────────────┤
│                                                                              │
│   销售数据              需求预测              供应商管理              物流追踪 │
│      │                    │                    │                  │          │
│      ▼                    ▼                    ▼                  ▼          │
│  ┌───────┐           ┌─────────┐         ┌──────────┐      ┌──────────┐     │
│  │  DCE  │──────────→│   SIF   │←────────│   SSE    │      │   SLT    │     │
│  │历史销售│           │库存预测 │         │供应商评估│      │物流追踪  │     │
│  └───────┘           │补货建议 │         │准入/绩效 │      │异常预警  │     │
│                      └────┬────┘         └────┬─────┘      └──────────┘     │
│                           │                    │                             │
│                           └────────────────────┘                             │
│                                        │                                     │
│                                        ▼                                     │
│                              ┌─────────────────┐                             │
│                              │   库存决策       │                             │
│                              │ • 补货量/时间    │                             │
│                              │ • 安全库存调整   │                             │
│                              │ • 供应商切换     │                             │
│                              └─────────────────┘                             │
│                                                                              │
│  依赖关系:                                                                   │
│  • SIF ←(hard)─ DCE (销售数据是库存预测必需输入)                            │
│  • SIF ←(soft)─ SSE (供应能力影响库存规划)                                  │
│  • SSE ←(soft)─ SIF + PRM + PCI (需求+选品+竞品要求用于评估)                │
│  • SSE →(provides)─ SIF (供应能力反馈闭环)                                  │
│                                                                              │
└──────────────────────────────────────────────────────────────────────────────┘
```

**工作流触发条件**:
- 用户提到 "库存预测"、"补货计划"、"供应商评估" 或 "物流追踪"

---

## 4. 技能依赖关系详解

### 4.1 强依赖 (Hard Dependencies)

强依赖表示上游 Skill 的输出是下游 Skill 的必需输入。

```
┌──────────────────────────────────────────────────────────────────────────────┐
│                           强依赖关系图 (Hard Dependencies)                     │
├──────────────────────────────────────────────────────────────────────────────┤
│                                                                              │
│  DCE ───────────────────────────────────────────────→ SIF                   │
│  (销售数据)                                          (库存预测必需输入)       │
│                                                                              │
└──────────────────────────────────────────────────────────────────────────────┘
```

| 下游 Skill | 上游 Skill | 依赖类型 | 说明 |
|-----------|-----------|---------|------|
| scm-inventory-forecaster | da-ecom-insights | hard | 历史销售数据是库存预测的必需输入 |

---

### 4.2 软依赖 (Soft Dependencies)

软依赖表示上游 Skill 的输出可以增强下游 Skill 的效果，但不是必需。

```
┌──────────────────────────────────────────────────────────────────────────────┐
│                           软依赖关系图 (Soft Dependencies)                     │
├──────────────────────────────────────────────────────────────────────────────┤
│                                                                              │
│  数据洞察层 ──────────────────────────────────────────────────────────────┐   │
│      │                                                                    │   │
│      ├──→ DAS ───→ PRM ───→ PJA ───→ SAL                                  │   │
│      │              │       │       │                                     │   │
│      ├──→ DCE ───→ SPA                                                    │   │
│      │              │                                                     │   │
│      ├──→ DVA ───→ PJA ────────┐                                         │   │
│      │              │          │                                         │   │
│      └──→ DSS ───→ BMC ────────┤                                         │   │
│                     │          │                                         │   │
│  产品企划层 ────────┼───────────┤                                         │   │
│      │              │          │                                         │   │
│      ├──→ PCI ───→ SAL ────────┤                                         │   │
│      │              │          │                                         │   │
│      └──→ PRM ───→ GSP ────────┘                                         │   │
│                     │                                                     │   │
│  品牌营销层 ────────┼───────────────────────────────────────────────────┐   │
│      │              │                                                   │   │
│      ├──→ BVE ───→ BMC                                                  │   │
│      │              │                                                   │   │
│      └──→ BVA ───→ BSG                                                  │   │
│                                                                              │
│  供应链层 ──────────────────────────────────────────────────────────────┐   │
│      │                                                                  │   │
│      └──→ SSE ←──→ SIF (双向)                                           │   │
│                                                                              │
└──────────────────────────────────────────────────────────────────────────────┘
```

**关键软依赖路径**:

| 下游 Skill | 上游 Skill | 数据/价值传递 |
|-----------|-----------|--------------|
| so-amazon-listing-optimizer | da-voc-sentiment-analyzer | 评价痛点数据用于卖点提炼 |
| so-amazon-listing-optimizer | pp-competitor-intelligence | 竞品情报用于差异化定位 |
| so-amazon-ppc-analyzer | da-ecom-insights | 整体销售数据用于广告决策 |
| so-amazon-ppc-analyzer | so-amazon-listing-optimizer | Listing质量影响广告表现 |
| so-multi-platform-listing-generator | so-amazon-listing-optimizer | Amazon优化用于多平台适配 |
| so-multi-platform-listing-generator | bm-marketing-content-suite | 内容用于多平台Listing |
| da-amazon-sorftime-research | pp-product-research-matrix | 选品方向用于类目深度分析 |
| pp-competitor-intelligence | so-amazon-competitor-monitor | 监控数据用于情报分析 |
| pp-competitor-intelligence | pp-product-research-matrix | 选品方向用于竞争分析 |
| pp-jtbd-analyzer | da-voc-sentiment-analyzer | 评价数据用于需求分析 |
| pp-jtbd-analyzer | pp-product-research-matrix | 选品方向用于需求验证 |
| bm-brand-voice-extractor | gtm-icp-profiler | 客户画像用于语调匹配 |
| bm-marketing-content-suite | bm-brand-voice-extractor | 语调用于内容生成 |
| bm-marketing-content-suite | da-social-sentiment-tracker | 舆情洞察用于内容策划 |
| bm-marketing-content-suite | gtm-gtm-strategy-planner | 上市策略用于内容规划 |
| seo-geo-optimizer | bm-marketing-content-suite | 内容用于SEO优化 |
| seo-geo-optimizer | bm-viral-video-analyzer | 视频用于搜索优化 |
| bm-viral-video-analyzer | bm-marketing-content-suite | 内容用于视频脚本 |
| scm-inventory-forecaster | scm-supplier-evaluator | 供应能力影响库存规划 |
| scm-supplier-evaluator | scm-inventory-forecaster | 需求预测用于评估供应能力 |
| scm-supplier-evaluator | pp-product-research-matrix | 选品要求用于供应商筛选 |
| scm-supplier-evaluator | pp-competitor-intelligence | 竞品要求用于供应商对标 |
| gtm-gtm-strategy-planner | pp-product-research-matrix | 选品数据支撑上市策略 |
| gtm-gtm-strategy-planner | gtm-icp-profiler | 画像支撑策略 |
| gtm-outreach-automation | gtm-icp-profiler | 画像用于外联定向 |
| gtm-outreach-automation | bm-marketing-content-suite | 内容用于外联消息 |
| gtm-outreach-automation | gtm-gtm-strategy-planner | 上市策略用于渠道拓展 |

---

### 4.3 可并行执行关系 (Parallel)

以下 Skill 对可以并行执行，提高效率：

```
┌──────────────────────────────────────────────────────────────────────────────┐
│                         可并行执行关系 (Parallel)                              │
├──────────────────────────────────────────────────────────────────────────────┤
│                                                                              │
│  ┌───────────────────┐        ┌───────────────────┐                          │
│  │  da-voc-sentiment │        │ da-social-sentiment│                          │
│  │    -analyzer      │◄──────►│    -tracker       │                          │
│  │    (站内舆情)      │ Parallel │    (站外舆情)      │                          │
│  └───────────────────┘        └───────────────────┘                          │
│                                                                              │
│  ┌───────────────────┐        ┌───────────────────┐                          │
│  │   pp-jtbd-analyzer │        │ pp-competitor-   │                          │
│  │    (需求分析)      │◄──────►│   intelligence   │                          │
│  │                   │ Parallel │    (竞争分析)      │                          │
│  └───────────────────┘        └───────────────────┘                          │
│                                                                              │
│  并行执行说明:                                                               │
│  • VOC分析 + 社媒追踪: 同时分析站内评价和站外舆情                            │
│  • JTBD分析 + 竞品情报: 同时研究用户需求和竞争格局                           │
│                                                                              │
└──────────────────────────────────────────────────────────────────────────────┘
```

---

### 4.4 输出供给关系 (Provides)

以下 Skill 的输出被多个下游 Skill 使用：

```
┌──────────────────────────────────────────────────────────────────────────────┐
│                           核心输出节点 (Key Providers)                         │
├──────────────────────────────────────────────────────────────────────────────┤
│                                                                              │
│  gtm-icp-profiler (ICP画像)                                                  │
│      ├──→ gtm-gtm-strategy-planner (上市策略)                                 │
│      ├──→ bm-marketing-content-suite (内容定向)                               │
│      ├──→ bm-brand-voice-extractor (语调匹配)                                 │
│      └──→ gtm-outreach-automation (外联定向)                                  │
│                                                                              │
│  da-ecom-insights (销售复盘)                                                   │
│      ├──→ scm-inventory-forecaster (库存预测)                                │
│      └──→ so-amazon-ppc-analyzer (广告优化)                                   │
│                                                                              │
│  bm-marketing-content-suite (内容套件)                                       │
│      ├──→ bm-viral-video-analyzer (视频脚本)                                  │
│      ├──→ seo-geo-optimizer (SEO内容)                                         │
│      └──→ gtm-outreach-automation (外联消息)                                  │
│                                                                              │
│  pp-product-research-matrix (选品矩阵)                                       │
│      ├──→ da-amazon-sorftime-research (类目分析)                              │
│      ├──→ gtm-gtm-strategy-planner (上市策略)                                 │
│      └──→ scm-supplier-evaluator (供应商筛选)                                 │
│                                                                              │
│  so-ecommerce-price-monitor (价格监控)                                       │
│      └──→ so-amazon-competitor-monitor (竞品监控)                             │
│                                                                              │
│  da-amazon-sorftime-research (Sorftime分析)                                  │
│      └──→ pp-jtbd-analyzer (需求验证)                                         │
│                                                                              │
│  da-voc-sentiment-analyzer (VOC分析)                                         │
│      ├──→ so-amazon-listing-optimizer (Listing优化)                           │
│      └──→ pp-jtbd-analyzer (JTBD分析)                                         │
│                                                                              │
│  da-social-sentiment-tracker (社媒追踪)                                      │
│      └──→ bm-marketing-content-suite (内容策划)                               │
│                                                                              │
│  so-amazon-listing-optimizer (Listing优化)                                   │
│      └──→ so-amazon-ppc-analyzer (广告优化)                                   │
│                                                                              │
│  pp-competitor-intelligence (竞品情报)                                       │
│      ├──→ scm-supplier-evaluator (供应商对标)                                 │
│      └──→ so-amazon-listing-optimizer (差异化定位)                            │
│                                                                              │
│  so-amazon-competitor-monitor (竞品监控)                                     │
│      └──→ pp-competitor-intelligence (情报分析)                               │
│                                                                              │
│  pp-jtbd-analyzer (JTBD分析)                                                 │
│      └──→ so-amazon-listing-optimizer (卖点提炼)                              │
│                                                                              │
│  bm-brand-voice-extractor (品牌语调)                                         │
│      └──→ bm-marketing-content-suite (内容生成)                               │
│                                                                              │
│  bm-viral-video-analyzer (视频分析)                                          │
│      └──→ seo-geo-optimizer (视频SEO)                                         │
│                                                                              │
│  gtm-gtm-strategy-planner (GTM策略)                                          │
│      ├──→ bm-marketing-content-suite (内容规划)                               │
│      └──→ gtm-outreach-automation (渠道拓展)                                  │
│                                                                              │
│  scm-inventory-forecaster (库存预测)                                          │
│      └──→ scm-supplier-evaluator (供应能力评估)                               │
│                                                                              │
│  scm-supplier-evaluator (供应商评估)                                          │
│      └──→ scm-inventory-forecaster (供应能力反馈)                             │
│                                                                              │
└──────────────────────────────────────────────────────────────────────────────┘
```

---

## 5. 路由约定

### 5.1 跨域协作触发条件

| 源域 | 目标域 | 触发条件 | 数据传递 |
|------|--------|---------|---------|
| 数据洞察 | 销售运营 | 竞品监控/价格监控触发深度分析 | 竞品ASIN列表、价格数据 |
| 数据洞察 | 产品企划 | 选品分析需要VOC验证 | 评价数据CSV |
| 产品企划 | 销售运营 | 竞品情报用于Listing差异化 | 竞品档案、差异化建议 |
| 产品企划 | 供应链 | 选品方向需要供应商评估 | 产品规格、质量要求 |
| GTM推广 | 品牌营销 | ICP画像确定后启动内容生产 | 客户画像卡片 |
| 品牌营销 | GTM推广 | 内容准备完成启动外联 | 内容套件、品牌语调指南 |
| 销售运营 | 供应链 | 销量预测需要补货建议 | 历史销售数据 |

### 5.2 智能路由规则

```yaml
# 基于意图的智能路由
routes:
  # 选品相关
  product_selection:
    keywords: ["选品", "市场分析", "产品研究", "Sorftime", "类目分析"]
    entry: da-amazon-sorftime-research
    next:
      - skill: pp-product-research-matrix
        condition: "需要多维度选品评估"
      - skill: pp-jtbd-analyzer
        condition: "需要需求验证"
  
  # 上市相关
  go_to_market:
    keywords: ["上市", "GTM", "发布", "launch", "市场进入"]
    entry: gtm-gtm-strategy-planner
    dependencies: [pp-product-research-matrix, gtm-icp-profiler]
    next:
      - skill: bm-marketing-content-suite
        condition: "需要内容准备"
      - skill: gtm-outreach-automation
        condition: "需要渠道拓展"
  
  # 运营优化相关
  operations:
    keywords: ["复盘", "周报", "ACoS", "Listing优化", "竞品降价"]
    entry: da-ecom-insights
    next:
      - skill: so-amazon-ppc-analyzer
        condition: "ACoS > 目标值"
      - skill: so-amazon-listing-optimizer
        condition: "CTR/CVR < 目标值"
      - skill: so-amazon-competitor-monitor
        condition: "竞品活动异常"
  
  # 供应链相关
  supply_chain:
    keywords: ["库存", "补货", "供应商", "物流", "forecast"]
    entry: scm-inventory-forecaster
    dependencies: [da-ecom-insights]
    next:
      - skill: scm-supplier-evaluator
        condition: "需要评估/切换供应商"
      - skill: scm-logistics-tracker
        condition: "需要追踪物流状态"
```

---

## 6. 版本历史

| 版本 | 日期 | 变更内容 |
|------|------|---------|
| 1.0.0 | 2026-04-10 | 初始版本，包含22个核心Skills的依赖关系图谱 |

---

## 附录: 快速参考

### 业务域代号对照

| 代号前缀 | 业务域 | 英文名称 |
|---------|--------|---------|
| so- | 销售运营 | Sales Operations |
| da- | 数据洞察 | Data Analytics |
| pp- | 产品企划 | Product Planning |
| bm- | 品牌营销 | Brand Marketing |
| scm- | 供应链管理 | Supply Chain Management |
| gtm- | GTM推广 | Go-to-Market |

### 复杂度定义

| 复杂度 | 长度限制 | 描述 |
|--------|---------|------|
| minimal | < 2000 chars | 简单任务，快速执行 |
| standard | < 4000 chars | 标准任务，大多数Skills |
| complex | < 8000 chars | 复杂工作流，多步骤处理 |

### 评分标准

| 分数 | 状态 | 说明 |
|------|------|------|
| 95+ | excellent | 优秀，可直接发布 |
| 85-94 | good | 良好，达到发布标准 |
| 70-84 | needs_optimization | 需要优化 |
| <70 | needs_refactor | 需要重构 |


---

## 附录 C: Skill 代码-目录双向映射表

> 单一事实源：code -> skill_dir -> capability

| 代码 | 目录 | 能力描述 | 验证状态 |
|------|------|----------|----------|
| SAL | skills/so-amazon-listing-optimizer | Amazon Listing优化专家 | ✅ |
| SCM | skills/so-amazon-competitor-monitor | Amazon竞品活动监控 | ✅ |
| SPA | skills/so-amazon-ppc-analyzer | Amazon PPC广告分析 | ✅ |
| SEP | skills/so-ecommerce-price-monitor | 跨平台价格监控 | ✅ |
| SMG | skills/so-multi-platform-listing-generator | 多平台Listing生成 | ✅ |
| DAS | skills/da-amazon-sorftime-research | Amazon Sorftime选品分析 | ✅ |
| DCE | skills/da-ecom-insights | 电商数据复盘专家 | ✅ |
| DML | skills/da-ecommerce-ml-modeling-advisor | 电商ML建模方案顾问 | ✅ |
| DSS | skills/da-social-sentiment-tracker | 社媒舆情追踪 | ✅ |
| DVA | skills/da-voc-sentiment-analyzer | VOC评价情感分析 | ✅ |
| CMR | skills/company-research | 公司级研究与尽调 | ✅ |
| CPS | skills/cross-border-product-selection | SKU级详情页选品数据采集 | ✅ |
| PCI | skills/pp-competitor-intelligence | 竞品情报收集 | ✅ |
| PJA | skills/pp-jtbd-analyzer | JTBD需求分析 | ✅ |
| PRM | skills/pp-product-research-matrix | 选品矩阵分析 | ✅ |
| BVE | skills/bm-brand-voice-extractor | 品牌语调提取 | ✅ |
| BMC | skills/bm-marketing-content-suite | 营销内容套件 | ✅ |
| BSG | skills/seo-geo-optimizer | GEO/AI搜索优化 | ✅ |
| BVA | skills/bm-viral-video-analyzer | 病毒视频分析 | ✅ |
| SIF | skills/scm-inventory-forecaster | 库存预测专家 | ✅ |
| SLT | skills/scm-logistics-tracker | 物流追踪 | ✅ |
| SSE | skills/scm-supplier-evaluator | 供应商评估 | ✅ |
| GSP | skills/gtm-gtm-strategy-planner | GTM策略规划 | ✅ |
| GIP | skills/gtm-icp-profiler | 客户画像定义 | ✅ |
| GOA | skills/gtm-outreach-automation | 外联自动化 | ✅ |

**映射文件**: layout/skills_master_index.yaml

---

## 附录 D: 路由阈值配置

> 每条路由条件附加 rule_id 与可量化阈值

| 路由ID | 从 | 到 | 条件 | 阈值 | 优先级 | 回退策略 |
|--------|----|-----|------|------|--------|----------|
| CBEC_R001 | DAS | PRM | 选品意图 | >= 0.7 | 1 | 返回 DAS 重新分析 |
| CBEC_R020 | CPS | PRM | SKU级详情页数据完成 | >= 0.7 | 1 | 返回 CPS 重新校验 |
| CBEC_R002 | PRM | PJA | 选品确认 | >= 0.75 | 2 | 返回 PRM 重新评估 |
| CBEC_R003 | PJA | SAL | JTBD验证通过 | >= 0.8 | 3 | 返回 PJA 重新分析 |
| CBEC_R004 | DVA | PJA | VOC分析完成 | >= 0.6 | 2 | 返回 DVA 重新分析 |
| CBEC_R005 | PCI | PJA | 竞品情报就绪 | >= 0.65 | 2 | 返回 PCI 重新收集 |
| CBEC_R006 | PRM | GSP | GTM上市意图 | >= 0.75 | 1 | 返回 PRM 完善数据 |
| CBEC_R007 | GSP | GIP | GTM策略定义 | >= 0.8 | 2 | 返回 GSP 重新规划 |
| CBEC_R008 | GIP | BVE | ICP画像完成 | >= 0.7 | 3 | 返回 GIP 重新画像 |
| CBEC_R009 | GIP | BMC | ICP画像完成 | >= 0.75 | 3 | 返回 GIP 重新画像 |
| CBEC_R010 | BVE | BMC | 品牌语调提取 | >= 0.7 | 4 | 返回 BVE 重新提取 |
| CBEC_R011 | BMC | GOA | 内容套件就绪 | >= 0.8 | 5 | 返回 BMC 重新生成 |
| CBEC_R012 | DCE | SPA | ACoS优化需求 | >= 0.6 | 2 | 返回 DCE 重新复盘 |
| CBEC_R013 | SAL | SPA | Listing质量>0.7 | >= 0.65 | 3 | 返回 SAL 重新优化 |
| CBEC_R014 | DVA | SAL | 痛点提取完成 | >= 0.6 | 2 | 返回 DVA 重新分析 |
| CBEC_R015 | PCI | SAL | 竞品情报就绪 | >= 0.65 | 2 | 返回 PCI 重新收集 |
| CBEC_R016 | DCE | SIF | 历史销售数据 | >= 0.8 | 1 | 返回 DCE (hard dep) |
| CBEC_R017 | SIF | SSE | 供应商评估需求 | >= 0.7 | 2 | 返回 SIF 重新预测 |
| CBEC_R018 | SSE | SIF | 供应能力反馈 | >= 0.65 | 2 | 返回 SSE 重新评估 |
| CBEC_R019 | PRM | SSE | 产品要求定义 | >= 0.6 | 2 | 返回 PRM 重新规划 |

**路由配置文件**: layout/routing_rules.yaml

---

## 附录 E: 冲突仲裁策略

> 并行分支汇合点冲突原因码与仲裁策略

| 冲突类型 | 原因码 | 描述 | 仲裁策略 | 处理优先级 |
|----------|--------|------|----------|------------|
| 数据冲突 | data_conflict | 数据来源不一致或缺失 | 优先使用最新数据 | P1 |
| 优先级冲突 | priority_conflict | 多个下游Skill优先级冲突 | 按业务域优先级排序: GTM > 营销 > 产品 > 供应链 | P2 |
| 时序冲突 | timing_conflict | 时间戳或版本冲突 | 时间戳优先，新版本覆盖 | P1 |
| 资源冲突 | resource_conflict | 资源竞争 | 队列优先级，先入先出 | P3 |
| 逻辑冲突 | logic_conflict | 逻辑判断结果不一致 | 共识投票，需人工介入 | P0 |

### 冲突处理流程

冲突检测
    │
    ├──→ 原因码识别 (data/priority/timing/resource/logic)
    │
    ├──→ 策略匹配 (查上表)
    │
    ├──→ 自动仲裁 (P1/P2/P3)
    │       │
    │       ├──→ 成功 ──→ 记录审计日志
    │       │
    │       └──→ 失败 ──→ 升级人工审核
    │
    └──→ 人工仲裁 (P0)
            │
            └──→ 记录审计日志 + 更新策略模板

---

**文档版本**: 1.1.0  
**更新日期**: 2026-04-10  
**Skills 数量**: 22  
**Hub 数量**: 4  
**关联关系**: 40+  
**覆盖领域**: 销售运营 / 数据洞察 / 产品企划 / 品牌营销 / 供应链 / GTM推广  
**路由规则**: 19 条  
**冲突策略**: 5 种
