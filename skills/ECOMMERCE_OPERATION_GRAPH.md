# E-Commerce Operations Skills Graph

> 本文档描述了 28 个跨境电商运营 Skills 之间的业务关联关系和数据流向。
> 覆盖四大领域：E-Commerce数据分析、Marketing营销推广、SCM供应链管理、SEO搜索优化
> 用于构建 Skills Graph，支持智能路由和链路推荐。

---

## 1. Skills 清单

| 代号 | Skill 名称 | 职责定位 | 所属领域 | 复杂度 |
|------|-----------|---------|----------|--------|
| EMH | ecom-main-hub | 电商数据分析主协调器 | E-Commerce | standard |
| ECP | ecom-csv-processor | CSV数据预处理 | E-Commerce | minimal |
| EDR | ecom-daily-report | 日报/周报生成 | E-Commerce | minimal |
| EMR | ecom-monthly-review | 月度复盘分析 | E-Commerce | standard |
| EQS | ecom-quarterly-strategy | 季度战略分析 | E-Commerce | standard |
| EPA | ecom-promo-analysis | 大促活动分析 | E-Commerce | standard |
| EPM | ecom-platform-price-monitor | 平台价格监控 | E-Commerce | standard |
| MMH | mkt-main-hub | 营销推广主协调器 | Marketing | complex |
| MAC | mkt-ad-creative | 广告创意生成 | Marketing | standard |
| MPA | mkt-paid-ads | 付费广告优化 | Marketing | standard |
| MCW | mkt-copywriting | 销售文案写作 | Marketing | standard |
| MES | mkt-email-sequence | 邮件营销序列 | Marketing | standard |
| MCE | mkt-cold-email | 冷邮件外联 | Marketing | standard |
| MSC | mkt-social-content | 社媒内容生成 | Marketing | standard |
| MLS | mkt-launch-strategy | 产品发布策略 | Marketing | complex |
| MCA | mkt-competitor-alternatives | 竞品差异化 | Marketing | standard |
| MCO | mkt-cro-optimization | 转化率优化 | Marketing | standard |
| SMH | scm-main-hub | 供应链主协调器 | SCM | complex |
| SIF | scm-inventory-forecaster | 库存预测 | SCM | standard |
| SSE | scm-supplier-evaluator | 供应商评估 | SCM | standard |
| SLO | scm-logistics-optimizer | 物流优化 | SCM | standard |
| SEO | seo-main-hub | SEO主协调器 | SEO | complex |
| STA | seo-technical-audit | 技术SEO审计 | SEO | standard |
| SCO | seo-content-optimizer | 内容SEO优化 | SEO | standard |
| SCA | seo-competitor-analyzer | 竞品SEO分析 | SEO | standard |
| SML | seo-multilingual | 多语言SEO | SEO | complex |
| SGO | seo-geo-optimizer | GEO/AI搜索优化 | SEO | complex |
| LSM | lute-skills-manage | Skills项目管理 | Tool | standard |

---

## 2. 主入口导航图 (Hub Layer)

```
                    ┌─────────────────────────────────────────────────────────────┐
                    │              E-Commerce Operations Skills                    │
                    │                      主入口导航层                             │
                    └─────────────────────────────────────────────────────────────┘
                                           │
           ┌───────────────┬───────────────┼───────────────┬───────────────┐
           │               │               │               │               │
           ▼               ▼               ▼               ▼               ▼
   ┌──────────────┐ ┌──────────────┐ ┌──────────────┐ ┌──────────────┐
   │   EMH        │ │   MMH        │ │   SMH        │ │   SEO        │
   │ ecom-main-   │ │  mkt-main-   │ │  scm-main-   │ │  seo-main-   │
   │    hub       │ │    hub       │ │    hub       │ │    hub       │
   │  电商分析     │ │   营销推广    │ │  供应链管理   │ │  SEO优化     │
   │   6个子Skill │ │  9个子Skill  │ │   3个子Skill │ │  5个子Skill  │
   └──────────────┘ └──────────────┘ └──────────────┘ └──────────────┘
```

---

## 3. 四领域工作流架构

### 3.1 E-Commerce 数据分析工作流

```
┌──────────────────────────────────────────────────────────────────────────────┐
│                         E-Commerce 数据分析层                                  │
├──────────────────────────────────────────────────────────────────────────────┤
│                                                                              │
│   订单CSV          数据预处理          日常分析         深度分析               │
│      │                  │                  │               │                 │
│      ▼                  ▼                  ▼               ▼                 │
│  ┌───────┐        ┌─────────┐        ┌──────────┐    ┌──────────────┐        │
│  │ 订单  │───────→│   ECP   │───────→│   EDR    │    │    EMR       │        │
│  │ 数据  │        │ CSV处理 │        │ 日报周报 │    │  月度复盘    │        │
│  └───────┘        └─────────┘        └──────────┘    └──────┬───────┘        │
│                                                             │                │
│                                                             ▼                │
│                                                      ┌──────────────┐        │
│                                                      │    EQS       │        │
│                                                      │  季度战略    │        │
│                                                      └──────┬───────┘        │
│                                                             │                │
│                      ┌──────────┐                           │                │
│                      │   EPA    │←──────────────────────────┘                │
│                      │ 大促分析 │                                            │
│                      └────┬─────┘                                            │
│                           │                                                  │
│                      ┌────▼─────┐                                            │
│                      │   EPM    │                                            │
│                      │ 价格监控 │                                            │
│                      └──────────┘                                            │
│                                                                              │
└──────────────────────────────────────────────────────────────────────────────┘
```

### 3.2 Marketing 营销工作流

```
┌──────────────────────────────────────────────────────────────────────────────┐
│                           Marketing 营销推广层                                 │
├──────────────────────────────────────────────────────────────────────────────┤
│                                                                              │
│   产品上市                    内容创作                    分发渠道           │
│      │                          │                          │                │
│      ▼                          ▼                          ▼                │
│  ┌────────┐              ┌─────────────┐             ┌──────────────┐       │
│  │  MLS   │              │    MAC      │             │    MPA       │       │
│  │GTM策略 │─────────────→│ 广告创意    │←────────────│ 付费广告     │       │
│  └───┬────┘              └──────┬──────┘             └──────────────┘       │
│      │                          │                                            │
│      │              ┌───────────┼───────────┐                                │
│      │              ▼           ▼           ▼                                │
│      │         ┌─────────┐ ┌─────────┐ ┌─────────┐                          │
│      │         │  MCW    │ │  MES    │ │  MSC    │                          │
│      │         │ 文案    │ │ 邮件    │ │ 社媒    │                          │
│      │         └────┬────┘ └────┬────┘ └────┬────┘                          │
│      │              │           │           │                                │
│      │              └───────┬───┴───────────┘                                │
│      │                      ▼                                                 │
│      │                 ┌─────────┐                                            │
│      └────────────────→│  MCO    │                                            │
│                        │ CRO优化 │                                            │
│                        └────┬────┘                                            │
│                             │                                                 │
│   竞品分析              冷邮件外联                                            │
│   ┌────────┐          ┌─────────┐                                             │
│   │  MCA   │          │  MCE    │                                             │
│   │竞品对标│          │ B2B外联 │                                             │
│   └────────┘          └─────────┘                                             │
│                                                                              │
└──────────────────────────────────────────────────────────────────────────────┘
```

### 3.3 SCM 供应链工作流

```
┌──────────────────────────────────────────────────────────────────────────────┐
│                           SCM 供应链管理                                       │
├──────────────────────────────────────────────────────────────────────────────┤
│                                                                              │
│   需求预测 ─────────────────→ 采购管理 ─────────────────→ 物流优化              │
│       │                         │                          │                 │
│       ▼                         ▼                          ▼                 │
│  ┌────────────┐          ┌────────────┐           ┌──────────────┐          │
│  │    SIF     │          │    SSE     │           │     SLO      │          │
│  │ 库存预测   │          │ 供应商评估 │           │ 物流优化     │          │
│  │ •安全库存  │          │ •1688调查  │           │ •路线规划    │          │
│  │ •补货规划  │          │ •验厂评估  │           │ •承运商选择  │          │
│  │ •大促备货  │          │ •准入审核  │           │ •成本测算    │          │
│  └────────────┘          └────────────┘           └──────────────┘          │
│                                                                              │
└──────────────────────────────────────────────────────────────────────────────┘
```

### 3.4 SEO 搜索优化工作流

```
┌──────────────────────────────────────────────────────────────────────────────┐
│                           SEO 搜索优化层                                       │
├──────────────────────────────────────────────────────────────────────────────┤
│                                                                              │
│   技术审计 ──→ 内容优化 ──→ 竞品分析 ──→ 多语言 ──→ GEO/AI搜索              │
│       │           │           │           │           │                      │
│       ▼           ▼           ▼           ▼           ▼                      │
│  ┌────────┐  ┌────────┐  ┌────────┐  ┌────────┐  ┌────────┐                 │
│  │  STA   │  │  SCO   │  │  SCA   │  │  SML   │  │  SGO   │                 │
│  │技术审计│  │内容优化│  │竞品SEO │  │多语言  │  │GEO优化 │                 │
│  │•速度   │  │•Title  │  │•关键词 │  │•hreflag│  │•Schema │                 │
│  │•索引   │  │•Meta   │  │•外链   │  │•地域   │  │•AI搜索 │                 │
│  │•移动   │  │•关键词 │  │•差距   │  │•翻译   │  │•可见性 │                 │
│  └────────┘  └────────┘  └────────┘  └────────┘  └────────┘                 │
│                                                                              │
└──────────────────────────────────────────────────────────────────────────────┘
```

---

## 4. 跨领域工作流组合

### 4.1 新品上市全链路 (New Product Launch)

```
Phase 1: SCM准备          Phase 2: 营销准备          Phase 3: 流量获取
    │                          │                          │
    ▼                          ▼                          ▼
┌─────────────┐          ┌─────────────┐          ┌─────────────┐
│    SMH      │          │    MMH      │          │    SEO      │
│  供应链     │          │  营销推广   │          │  SEO优化    │
└──────┬──────┘          └──────┬──────┘          └──────┬──────┘
       │                        │                        │
       ├──→ SIF 库存预测        ├──→ MLS GTM策略         ├──→ SCO 内容优化
       │                        │                        │
       └──→ SSE 供应商确认      ├──→ MAC 广告创意         └──→ SGO GEO优化
                              │
                              ├──→ MCW 文案创作
                              │
                              └──→ MES 邮件序列
```

**链路说明**：
1. **SCM准备**: 库存预测(SIF)确保备货充足，供应商评估(SSE)确认供应稳定
2. **营销准备**: GTM策略(MLS)规划上市，广告创意(MAC)+文案(MCW)+邮件(MES)准备素材
3. **流量获取**: 内容SEO优化(SCO)提升搜索排名，GEO优化(SGO)提升AI搜索可见性

### 4.2 大促活动全链路 (Promotion Campaign)

```
历史分析 ──→ 备货规划 ──→ 营销执行 ──→ 物流准备 ──→ 效果追踪
    │            │            │            │            │
    ▼            ▼            ▼            ▼            ▼
┌────────┐  ┌────────┐  ┌────────┐  ┌────────┐  ┌────────┐
│  EPA   │  │  SIF   │  │  MMH   │  │  SLO   │  │  EPA   │
│历史活动│  │大促备货│  │营销推广│  │物流方案│  │效果分析│
│分析    │  │预测    │  │        │  │        │  │        │
└────────┘  └────────┘  └───┬────┘  └────────┘  └────────┘
                            │
                    ┌───────┼───────┐
                    ▼       ▼       ▼
                 ┌────┐  ┌────┐  ┌────┐
                 │MAC │  │MPA │  │MES │
                 │创意│  │投放│  │邮件│
                 └────┘  └────┘  └────┘
```

**链路说明**：
1. **历史分析**: EPA 分析历次大促数据，提取有效经验
2. **备货规划**: SIF 基于预测和历史数据做备货规划
3. **营销执行**: MAC(创意)+MPA(投放)+MES(邮件)组合推广
4. **物流准备**: SLO 规划大促物流方案，应对订单洪峰
5. **效果追踪**: EPA 分析本次活动效果，形成闭环

### 4.3 转化率优化链路 (CRO Optimization)

```
技术诊断 ──→ 内容优化 ──→ CRO策略 ──→ 文案优化
    │            │            │            │
    ▼            ▼            ▼            ▼
┌────────┐  ┌────────┐  ┌────────┐  ┌────────┐
│  STA   │  │  SCO   │  │  MCO   │  │  MCW   │
│技术审计│  │SEO内容 │  │CRO优化 │  │销售文案│
└────────┘  └────────┘  └────────┘  └────────┘
```

**链路说明**：
1. **STA** 诊断网站技术问题（速度、移动端体验）
2. **SCO** 优化页面内容（Title、Meta、关键词布局）
3. **MCO** 制定CRO策略，识别转化瓶颈
4. **MCW** 撰写高转化文案，执行A/B测试

---

## 5. Skills 关联关系矩阵

### 5.1 上游依赖关系（谁向我提供输入）

| Skill | 上游输入来源 | 输入类型 |
|-------|-------------|---------|
| **EMH** | - | 用户需求（Hub入口） |
| **ECP** | - | 原始CSV数据 |
| **EDR** | ECP | 预处理后的订单数据 |
| **EMR** | ECP | 预处理后的月度数据 |
| **EQS** | EMR, ECP | 月报+原始季度数据 |
| **EPA** | ECP | 活动期订单数据 |
| **EPM** | - | 平台ASIN/URL |
| **MMH** | - | 用户需求（Hub入口） |
| **MAC** | MLS, MCA, MMH | GTM策略、竞品分析 |
| **MPA** | MAC, MLS | 广告创意、策略方向 |
| **MCW** | MAC, MES, MLS | 创意方向、邮件场景 |
| **MES** | MLS, MCW | 策略、文案素材 |
| **MCE** | MMH | B2B目标列表 |
| **MSC** | MAC, MCW | 创意、文案 |
| **MLS** | MCA, MMH | 竞品分析、产品信息 |
| **MCA** | - | 竞品列表（独立输入） |
| **MCO** | STA, SCO, MCW | 技术诊断、内容优化、文案 |
| **SMH** | - | 用户需求（Hub入口） |
| **SIF** | - | 历史订单、库存数据 |
| **SSE** | - | 1688链接、供应商信息 |
| **SLO** | SIF, SSE | 预测结果、供应商位置 |
| **SEO** | - | 用户需求（Hub入口） |
| **STA** | - | 网站URL |
| **SCO** | STA, SCA | 技术审计结果、竞品分析 |
| **SCA** | - | 竞品URL、关键词 |
| **SML** | SCO | 内容优化结果 |
| **SGO** | SCO, SCA | 内容、竞品分析 |
| **LSM** | - | Skills列表、项目定义 |

### 5.2 下游路由关系（我向谁输出）

| Skill | 下游输出目标 | 输出内容 |
|-------|-------------|---------|
| **EMH** | EDR, EMR, EQS, EPA, EPM | Skill路由、工作流编排 |
| **ECP** | EDR, EMR, EQS, EPA | 标准化CSV、数据质量报告 |
| **EDR** | - | 日报报告（链路终点） |
| **EMR** | EQS | 月报分析、KPI诊断 |
| **EQS** | - | 季度战略报告（链路终点） |
| **EPA** | - | 活动效果报告（链路终点） |
| **EPM** | - | 价格预警、重定价建议（链路终点） |
| **MMH** | MAC, MPA, MCW, MES, MSC, MLS, MCE, MCA, MCO | Skill路由、营销策略 |
| **MAC** | MPA, MSC, MCW | 广告创意素材 |
| **MPA** | - | 投放方案（链路终点） |
| **MCW** | MAC, MES, MSC, MCO | 销售文案 |
| **MES** | - | 邮件序列（链路终点） |
| **MCE** | - | 冷邮件（链路终点） |
| **MSC** | - | 社媒内容（链路终点） |
| **MLS** | MAC, MCW, MES, MPA | GTM方案、时间线 |
| **MCA** | MLS, MCW | 竞品矩阵、定位声明 |
| **MCO** | - | CRO方案（链路终点） |
| **SMH** | SIF, SSE, SLO | Skill路由、供应链方案 |
| **SIF** | SLO | 需求预测、补货建议 |
| **SSE** | SLO | 供应商画像、风险评估 |
| **SLO** | - | 物流方案（链路终点） |
| **SEO** | STA, SCO, SCA, SML, SGO | Skill路由、SEO方案 |
| **STA** | SCO | 技术审计报告、修复建议 |
| **SCO** | SGO, SML | 页面优化建议 |
| **SCA** | SCO, SGO | 竞品对比报告 |
| **SML** | - | hreflang配置（链路终点） |
| **SGO** | - | Schema标记、GEO策略（链路终点） |
| **LSM** | - | 项目配置（链路终点） |

---

## 6. 关联强度评级

| 关联对 | 关系类型 | 强度 | 说明 |
|--------|---------|------|------|
| ECP → EDR | 数据依赖 | ⭐⭐⭐⭐⭐ | CSV处理是日报的必要前置 |
| ECP → EMR | 数据依赖 | ⭐⭐⭐⭐⭐ | CSV处理是月报的必要前置 |
| EMR → EQS | 分析依赖 | ⭐⭐⭐⭐⭐ | 月报是季度战略的基础 |
| MAC → MPA | 素材依赖 | ⭐⭐⭐⭐⭐ | 付费广告需要创意素材 |
| MCW → MES | 内容依赖 | ⭐⭐⭐⭐⭐ | 邮件需要文案内容 |
| SIF → SLO | 规划依赖 | ⭐⭐⭐⭐⭐ | 物流需要基于库存预测 |
| SSE → SLO | 位置依赖 | ⭐⭐⭐⭐ | 物流需要供应商位置信息 |
| STA → SCO | 诊断依赖 | ⭐⭐⭐⭐ | 内容优化需基于技术诊断 |
| SCO → SGO | 优化依赖 | ⭐⭐⭐⭐ | GEO优化需基于内容优化 |
| MLS → MAC | 策略依赖 | ⭐⭐⭐⭐ | 创意需符合GTM策略 |
| MLS → MCW | 策略依赖 | ⭐⭐⭐⭐ | 文案需符合GTM策略 |
| MCA → MLS | 洞察依赖 | ⭐⭐⭐⭐ | 产品发布需竞品洞察 |
| MCO → MCW | 转化依赖 | ⭐⭐⭐⭐ | CRO策略指导文案优化 |
| EMH → EDR | 路由依赖 | ⭐⭐⭐⭐ | Hub路由到日报Skill |
| MMH → MAC | 路由依赖 | ⭐⭐⭐⭐ | Hub路由到创意Skill |
| SMH → SIF | 路由依赖 | ⭐⭐⭐⭐ | Hub路由到库存预测 |
| SEO → SCO | 路由依赖 | ⭐⭐⭐⭐ | Hub路由到内容优化 |

---

## 7. Skills Graph 应用建议

### 7.1 智能路由场景

基于本 Graph，可以实现以下智能功能：

1. **自动链路推荐**：用户启动 ECP 后，自动推荐后续可能的 Skills（EDR/EMR/EQS）
2. **信息预填充**：上游 Skill 的输出自动作为下游 Skill 的输入提示
3. **依赖检查**：在执行某 Skill 前，检查是否建议先执行上游 Skills
4. **断点续传**：用户可以在链路任意节点继续，系统推荐后续 Skills
5. **跨领域协同**：识别需要多 Hub 协作的复杂场景（如新品上市）

### 7.2 Graph 查询示例

```yaml
# 查询：从数据清洗到季度战略的完整链路
query: path from ECP to EQS
result: [ECP, EMR, EQS]

# 查询：新品上市需要哪些 Skills
query: new product launch skills
result: [SMH(SIF,SSE), MMH(MLS,MAC,MCW,MES), SEO(SCO,SGO)]

# 查询：哪些 Skills 可以直接产出可执行资产
query: skills with no downstream
result: [EDR, EQS, EPA, EPM, MPA, MES, MCE, MSC, MCO, SLO, SML, SGO]

# 查询：哪些 Skills 需要数据预处理
query: upstream of EDR
result: [ECP]

# 查询：CRO优化链路
query: cro optimization path
result: [STA, SCO, MCO, MCW]
```

---

## 8. 使用指南

### 8.1 Hub 路由决策

| 用户需求场景 | 推荐入口 | 说明 |
|-------------|---------|------|
| 电商订单数据分析 | EMH (ecom-main-hub) | 统筹日报/月报/季度分析 |
| 营销推广执行 | MMH (mkt-main-hub) | 统筹广告/文案/社媒/邮件 |
| 供应链管理 | SMH (scm-main-hub) | 统筹库存/供应商/物流 |
| SEO优化 | SEO (seo-main-hub) | 统筹技术/内容/竞品/GEO |
| 多项目Skill管理 | LSM (lute-skills-manage) | 项目级Skill编排 |

### 8.2 典型工作流路径

**路径1: 日常销售监控**
```
订单CSV → ECP → EDR → EPM
```

**路径2: 月度经营复盘**
```
30天CSV → ECP → EMR → EQS
```

**路径3: 新品上市**
```
SIF(备货) → SSE(供应商) → MLS(GTM) → MAC(创意) → SCO(SEO) → SGO(GEO)
```

**路径4: 大促活动**
```
EPA(历史) → SIF(备货) → MAC(创意) + MPA(投放) + MES(邮件) → SLO(物流) → EPA(复盘)
```

**路径5: 转化率优化**
```
STA(技术诊断) → SCO(内容) → MCO(CRO) → MCW(文案)
```

**路径6: B2B外联**
```
MCA(竞品) → MLS(定位) → MCE(冷邮件)
```

---

## 9. 闭环设计说明

### 9.1 为什么这些 Skills 是闭环的

每个 Skill 都被设计成**独立可运行**的单元：

1. **输入独立**：每个 Skill 都有明确的输入接口，不强制依赖其他 Skill 的输出
2. **输出完整**：每个 Skill 都产生完整的、可直接使用的输出
3. **路由可选**：下游路由是"推荐"而非"强制"，Skill 可以独立完成任务
4. **资源内置**：所有参考文档已整合到 `references/` 目录，无外部路径依赖

### 9.2 关联关系的本质

Skills 之间的关联是**业务关联**，而非**技术依赖**：

| 关联类型 | 说明 | 示例 |
|---------|------|------|
| **数据流关联** | 输出数据可作为另一 Skill 的输入 | ECP 的标准化 CSV → EDR 的日报 |
| **决策链路关联** | 构成决策链条的上下游 | EMR → EQS（月报支撑季度战略） |
| **补充验证关联** | 提供交叉验证的视角 | STA 技术诊断 → SCO 内容优化 |
| **专业分工关联** | 不同专业领域的协作 | APD 设计 → TPG 工程化 |

### 9.3 独立运行 vs 链路协作

| 模式 | 适用场景 | 优势 |
|------|---------|------|
| **独立运行** | 单一任务、快速响应 | 启动快、资源占用少 |
| **链路协作** | 复杂项目、系统决策 | 信息流转、决策质量高 |

---

## 10. Skill 简称对照表

| 简称 | 全称 | 所属领域 | 简称 | 全称 | 所属领域 |
|------|------|----------|------|------|----------|
| EMH | ecom-main-hub | E-Commerce | MMH | mkt-main-hub | Marketing |
| ECP | ecom-csv-processor | E-Commerce | MAC | mkt-ad-creative | Marketing |
| EDR | ecom-daily-report | E-Commerce | MPA | mkt-paid-ads | Marketing |
| EMR | ecom-monthly-review | E-Commerce | MCW | mkt-copywriting | Marketing |
| EQS | ecom-quarterly-strategy | E-Commerce | MES | mkt-email-sequence | Marketing |
| EPA | ecom-promo-analysis | E-Commerce | MCE | mkt-cold-email | Marketing |
| EPM | ecom-platform-price-monitor | E-Commerce | MSC | mkt-social-content | Marketing |
| SMH | scm-main-hub | SCM | MLS | mkt-launch-strategy | Marketing |
| SIF | scm-inventory-forecaster | SCM | MCA | mkt-competitor-alternatives | Marketing |
| SSE | scm-supplier-evaluator | SCM | MCO | mkt-cro-optimization | Marketing |
| SLO | scm-logistics-optimizer | SCM | SEO | seo-main-hub | SEO |
| LSM | lute-skills-manage | Tool | STA | seo-technical-audit | SEO |
| | | | SCO | seo-content-optimizer | SEO |
| | | | SCA | seo-competitor-analyzer | SEO |
| | | | SML | seo-multilingual | SEO |
| | | | SGO | seo-geo-optimizer | SEO |

---

## 11. 复杂度分布

| 复杂度 | 数量 | Skills |
|--------|------|--------|
| **minimal** | 2 | ECP, EDR |
| **standard** | 20 | EMH, EMR, EQS, EPA, EPM, MAC, MPA, MCW, MES, MCE, MSC, MCA, MCO, SIF, SSE, SLO, STA, SCO, SCA, LSM |
| **complex** | 6 | MMH, MLS, SMH, SEO, SML, SGO |

---

## 12. 扩展建议

当新增 Skills 时，建议更新本 Graph：

1. **添加节点**：在 Skills 清单中增加新 Skill
2. **定义关联**：明确新 Skill 的上游输入和下游输出
3. **标注强度**：评估与其他 Skills 的关联强度
4. **更新链路**：检查是否形成新的业务链路
5. **验证闭环**：确保新 Skill 本身是闭环的
6. **分配领域**：明确新 Skill 所属的业务领域

---

**文档版本**: 1.0.0  
**创建日期**: 2026-04-09  
**Skills 数量**: 28  
**Hub 数量**: 4  
**关联关系**: 40+  
**覆盖领域**: E-Commerce / Marketing / SCM / SEO


---

## 13. Hub 节点标准接口

> 为 Hub 节点增加标准输入输出接口与降级规则

### 13.1 EMH (ecom-main-hub) 标准接口

**输入接口**:
```yaml
input_schema:
  user_intent: { type: string, required: true }
  data_source: { type: enum, values: [csv, api, manual], default: csv }
  time_range: { start: date, end: date }
  priority: { type: enum, values: [low, normal, high], default: normal }
```

**输出接口**:
```yaml
output_schema:
  routing_decision: { type: enum, values: [EDR, EMR, EQS, EPA, EPM] }
  confidence: { type: float, range: [0.0, 1.0] }
  fallback_available: { type: boolean }
```

**降级规则**:
| 条件 | 降级策略 | 说明 |
|------|----------|------|
| confidence < 0.5 | request_clarification | 返回用户澄清意图 |
| data_source unavailable | use_cached_data | 使用缓存数据 |
| timeout > 30s | simplified_mode | 简化分析模式 |
| csv_format_error | manual_entry_mode | 切换到手动输入 |

---

### 13.2 MMH (mkt-main-hub) 标准接口

**输入接口**:
```yaml
input_schema:
  user_intent: { type: string, required: true }
  marketing_stage: { type: enum, values: [awareness, consideration, conversion, retention] }
  budget_range: { min: number, max: number }
  target_audience: { demographics: object, personas: array }
```

**输出接口**:
```yaml
output_schema:
  routing_decision: { type: enum, values: [MAC, MPA, MCW, MES, MSC, MLS, MCE, MCA, MCO] }
  confidence: { type: float, range: [0.0, 1.0] }
  fallback_available: { type: boolean }
  recommended_sequence: { type: array }
```

**降级规则**:
| 条件 | 降级策略 | 说明 |
|------|----------|------|
| confidence < 0.5 | request_clarification | 返回用户澄清意图 |
| budget_range.max < 1000 | low_budget_mode | 低预算模式(简化版) |
| target_audience missing | generic_mode | 通用受众模式 |
| creative_assets unavailable | text_only_mode | 仅文本模式 |

---

### 13.3 SMH (scm-main-hub) 标准接口

**输入接口**:
```yaml
input_schema:
  user_intent: { type: string, required: true }
  supply_chain_stage: { type: enum, values: [forecasting, procurement, logistics] }
  urgency_level: { type: enum, values: [low, medium, high], default: medium }
  historical_data_range: { months: number }
```

**输出接口**:
```yaml
output_schema:
  routing_decision: { type: enum, values: [SIF, SSE, SLO] }
  confidence: { type: float, range: [0.0, 1.0] }
  fallback_available: { type: boolean }
  risk_level: { type: enum, values: [low, medium, high] }
```

**降级规则**:
| 条件 | 降级策略 | 说明 |
|------|----------|------|
| historical_data unavailable | use_industry_benchmark | 使用行业基准数据 |
| supplier_api timeout | use_cached_supplier_data | 使用缓存供应商数据 |
| forecast_confidence < 0.6 | conservative_mode | 保守预测模式 |
| logistics_tracking_error | static_estimate_mode | 静态估算模式 |

---

### 13.4 SEO (seo-main-hub) 标准接口

**输入接口**:
```yaml
input_schema:
  user_intent: { type: string, required: true }
  website_url: { type: string, format: url }
  target_markets: { type: array, items: string }
  priority_keywords: { type: array, items: string }
  competitor_urls: { type: array, items: string, optional: true }
```

**输出接口**:
```yaml
output_schema:
  routing_decision: { type: enum, values: [STA, SCO, SCA, SML, SGO] }
  confidence: { type: float, range: [0.0, 1.0] }
  fallback_available: { type: boolean }
  estimated_impact: { traffic: number, ranking: number }
```

**降级规则**:
| 条件 | 降级策略 | 说明 |
|------|----------|------|
| website unaccessible | use_cached_audit | 使用上次审计结果 |
| crawling blocked | manual_input_mode | 切换到手动输入 |
| target_markets missing | single_market_mode | 单市场模式 |
| priority_keywords empty | auto_extract_keywords | 自动提取关键词 |

---

## 14. 跨域链路回退路径

> 补充跨域链路的回退路径和降级规则

### 14.1 新品上市全链路 (New Product Launch)

**主链路**: SCM准备 → GTM准备 → 营销准备 → 流量获取

| 链路节点 | 失败条件 | 回退路径 | 降级策略 |
|----------|----------|----------|----------|
| SIF → GSP | 库存预测失败 | SIF → SSE → GSP | 先完成供应商评估再规划GTM |
| GSP → GIP | 策略定义不清 | GSP → PRM → GSP | 返回选品重新评估 |
| GIP → BMC | 画像创建失败 | GIP → generic_persona → BMC | 使用通用画像 |
| BMC → SCO | 内容生成失败 | BMC → text_outline → SCO | 仅使用大纲优化 |

### 14.2 大促活动全链路 (Promotion Campaign)

**主链路**: 历史分析 → 备货规划 → 营销执行 → 物流准备 → 效果追踪

| 链路节点 | 失败条件 | 回退路径 | 降级策略 |
|----------|----------|----------|----------|
| EPA → SIF | 历史数据不足 | EPA → industry_avg → SIF | 使用行业平均数据 |
| SIF → MAC | 预测置信度低 | SIF → conservative → MAC | 保守备货，减少营销投入 |
| MAC → MPA | 创意生成失败 | MAC → template_mode → MPA | 使用模板创意 |
| MPA → SLO | 投放数据异常 | MPA → manual_review → SLO | 人工审核后继续 |

### 14.3 转化率优化链路 (CRO Optimization)

**主链路**: 技术诊断 → 内容优化 → CRO策略 → 文案优化

| 链路节点 | 失败条件 | 回退路径 | 降级策略 |
|----------|----------|----------|----------|
| STA → SCO | 网站无法访问 | STA → cached_audit → SCO | 使用缓存审计结果 |
| SCO → MCO | 内容优化失败 | SCO → partial_optimization → MCO | 部分优化继续 |
| MCO → MCW | CRO策略冲突 | MCO → ab_test_default → MCW | 使用默认A/B方案 |

---

## 15. 更新后的依赖关系矩阵 (含 rule_id 与阈值)

### 15.1 上游依赖关系（增强版）

| Skill | 上游输入来源 | 输入类型 | rule_id | threshold | fallback |
|-------|-------------|---------|---------|-----------|----------|
| EDR | ECP | 预处理后的订单数据 | ECOM_R001 | 0.8 | ECP |
| EMR | ECP | 预处理后的月度数据 | ECOM_R002 | 0.8 | ECP |
| EQS | EMR, ECP | 月报+原始季度数据 | ECOM_R003 | 0.85 | EMR |
| MPA | MAC, MLS | 广告创意、策略方向 | ECOM_R012 | 0.85 | MAC |
| MCW | MAC, MES, MLS | 创意方向、邮件场景 | ECOM_R013 | 0.75 | MAC |
| SLO | SIF, SSE | 预测结果、供应商位置 | ECOM_R018 | 0.7 | SIF |
| SCO | STA, SCA | 技术审计结果、竞品分析 | ECOM_R014 | 0.7 | STA |
| MCO | STA, SCO, MCW | 技术诊断、内容优化、文案 | ECOM_R019 | 0.65 | STA |

### 15.2 下游路由关系（增强版）

| Skill | 下游输出目标 | 输出内容 | rule_id | threshold |
|-------|-------------|---------|---------|-----------|
| EMH | EDR, EMR, EQS, EPA, EPM | Skill路由、工作流编排 | ECOM_R001~R005 | 0.75~0.85 |
| ECP | EDR, EMR, EQS, EPA | 标准化CSV、数据质量报告 | - | - |
| MMH | MAC, MPA, MCW, MES, MSC, MLS, MCE, MCA, MCO | Skill路由、营销策略 | ECOM_R006~R009 | 0.75~0.85 |
| MAC | MPA, MSC, MCW | 广告创意素材 | ECOM_R012 | 0.85 |
| SMH | SIF, SSE, SLO | Skill路由、供应链方案 | ECOM_R016~R018 | 0.7~0.8 |
| SEO | STA, SCO, SCA, SML, SGO | Skill路由、SEO方案 | - | - |

**完整路由配置**: `layout/routing_rules.yaml`  
**冲突策略**: 参见 `skills/CBEC_CROSS_BORDER_SKILLS_GRAPH.md` 附录 E

---

**文档版本**: 1.1.0  
**更新日期**: 2026-04-10  
**Skills 数量**: 28  
**Hub 数量**: 4  
**关联关系**: 40+  
**路由规则**: 20 条  
**降级策略**: 16 种
