---
title: 路特星链 (Lute StarLink) 产品需求文档 v1.0
doc_type: prd
module: lute-starlink
topic: product-requirements-fullstack
status: draft
created: 2026-06-28
updated: 2026-06-28
owner: self
source: human+ai
---

# 路特星链 (Lute StarLink) 完整前后端 PRD v1.0

> 让每一个业务问题上链解决，提效业务、替代业务。

---

## 目录

1. [产品定位与愿景](#1-产品定位与愿景)
2. [参考网站分析 (paper2skills)](#2-参考网站分析)
3. [信息架构 (全站地图)](#3-信息架构)
4. [全局框架设计](#4-全局框架设计)
5. [页面详细设计](#5-页面详细设计)
6. [设计系统 (Design System)](#6-设计系统)
7. [后端 API 设计](#7-后端-api-设计)
8. [数据模型](#8-数据模型)
9. [组件树与前端工程](#9-组件树与前端工程)
10. [开发路线图](#10-开发路线图)
11. [附录: 能力迁移对照表](#11-附录)

---

## 1. 产品定位与愿景

### 1.1 一句话定位

**路特星链** 是将 AI Agent Skill 链入业务决策闭环的操作系统——让业务问题像区块链交易一样，被一条可追溯、可验证、可执行的 Skill 链路解决。

### 1.2 与 paper2skills 的差异化

| 维度 | paper2skills | 路特星链 |
|------|-------------|---------|
| **核心资产** | 1054 个 ML 论文萃取 Skill | 81 个生产级 Agent Skill + 5 个 Hub 编排器 |
| **知识来源** | 顶会论文 (NeurIPS/KDD/ICML) | 跨境电商实战方法论 + Iron Law Testing |
| **执行能力** | 可运行代码模板 | 知识工程管线 + Skill 编排 + 六维评估 |
| **差异化** | 学术→业务的翻译层 | 业务→Skill→执行→优化的闭环 |
| **核心用户** | 母婴跨境品牌 + 数据科学家 | 全行业业务团队 + Skill 创建者 |
| **产品形态** | Playbook 参考系统 | Skill 操作系统 (创建+路由+执行+优化) |

### 1.3 核心价值主张

1. **业务问题上链** — 每个业务问题都可以被建模为一条 Skill 工作流链路
2. **能力可追溯** — 每个 Skill 输出都有来源、证据和路由规则
3. **持续优化闭环** — Eval → Opt → Re-eval 循环保证质量
4. **知识工程化** — 文档/业务知识可被系统性提取、标准化、分桶、分析

### 1.4 目标用户

| 角色 | 核心任务 | 产品价值 |
|------|---------|---------|
| **业务负责人** | 判断业务方向、分配资源 | 看到完整的业务能力地图和每条链路的 ROI |
| **运营经理** | 数据分析、Listing 优化、竞品监控 | 从数据直接路由到可执行的优化动作 |
| **Skill 创建者** | 创建、评估、优化 Agent Skill | 一站式 Skill 生命周期管理 |
| **技术负责人** | 评估 AI 能力建设路线 | 看到能力成熟度、依赖关系和投入产出 |

---

## 2. 参考网站分析

### 2.1 paper2skills 框架概览

paper2skills 是一个**静态 HTML + 纯前端**的多页面网站，核心特征：

**导航体系 (双层侧栏)**
- 主导航 (9 项): 总览、业务诊断、AI对话、场景手册、方案库、智能体广场、智能体报告、能力路线图、成熟度报告
- 知识图谱 (5 项): 按领域、按主题、业务工作流、关系图谱、全部 Skills

**页面布局统一模板**
- 固定顶栏: hamburger + 品牌标识 + 全局搜索 + CTA + 飞书登录
- 左侧可折叠侧栏 (220px)
- 主内容区 (flex-grow)

**首页设计模式**
- Hero 区域: badge → 标题 → lead → 双 CTA → 胶囊快捷入口 → 角色 tab
- 业务卡片网格 (14 cards in 3-col layout)
- CEO 视角 (路线图预览 + 三阶段 ROI)
- 数据科学家视角 (高连接度 Skills + 竞品对比表 + 图谱入口)
- 领域浏览器 (25 domains with counts)
- 免费试用 banner

**场景手册页设计**
- 页面标题 + lead 描述
- 标签过滤 (横向标签 pills)
- 搜索框 + 标签按钮组合筛选
- 场景卡片网格 (带进度条)

**智能体广场页设计**
- Hero stats (21 agents / 7 scenes / 30+ skills)
- 分类过滤 pills
- Agent 卡片: 图标 + 名称 + 类别标签 + 状态指示 + 描述 + 关联 Skills + ROI + 调用按钮

**CSS 设计系统 (Smartisan / Linear 风格)**
- 主色调: `#B5323E` (暗红)
- 背景: `#F6F6F6` (浅灰)
- 侧栏导航: `#1C2B3A` (深蓝灰)
- 字体: 系统字体栈 (未使用商业字体)
- 圆角系统: 2-12px 渐进

### 2.2 框架迁移决策

| paper2skills 模块 | 路特星链 迁移方案 | 迁移理由 |
|-------------------|-----------------|---------|
| 总览 (Home) | **首页大屏** — 保留 Hero + Tab + 角色快速入口，增加实时数据 | 框架复用，内容换成我们的业务域和能力 |
| 场景手册 (Playbooks) | **业务连廊** — 从 33 本静态手册改为 4 条动态工作流链路 + 路由展示 | 我们的核心资产是路由规则和工作流 |
| 智能体广场 (Agents) | **星链广场** — 从 21 个 Agent 改为 81 个 Skill 卡片 + 5 个 Hub | 展示我们的完整能力图谱 |
| 业务诊断中心 | **诊断中心** — 保留诊断概念，改为基于 Skill Eval 评分的质量诊断 | 对接 lute-skills-eval 的六维评分 |
| AI 知识库对话 | **链上对话** — 保留 AI Chat 概念，改为基于 Routing Rules 的意图路由 | 对接 routing_rules.yaml |
| AI 能力路线图 | **星链路线图** — 从 12 月 3 阶段改为我们的开发路线图 + Skill 生态扩展计划 | 对接项目实际的演进路径 |
| 成熟度报告 | **生态报告** — 从企业成熟度改为 Skill 生态健康度报告 | 对接 lute-skills-eval 的批量评估 |
| 按领域浏览 | 合并入 **知识图谱** — 领域 → 子图筛选 | 与图谱可视化合并 |
| 技能关系图谱 | **知识图谱** — 保留并增强，使用我们的 71 节点/84 边数据 | 对接 graph-node-map + graph-edge-map |
| 全部 Skills | 合并入 **星链广场** — 搜索 + 过滤 + 卡片 | 对接 skills_structure.csv |
| 方案库 | **移除** — 404 页面，且我们的 Skill 本身就是方案 | — |

---

## 3. 信息架构

### 3.1 全站地图

```
路特星链 (lute-starlink)
│
├─ 🏠 首页 (/)
│   ├─ Hero 大屏
│   ├─ 角色入口 (业务 / 创建者 / 决策层)
│   ├─ 六域能力卡片
│   ├─ 实时星链数据 (Skills 总数 / Hub 数 / 路由规则数)
│   └─ 快速启动面板
│
├─ 🌐 星链广场 (/catalog)
│   ├─ Skill 搜索 + 多维筛选
│   ├─ 81 Skill 卡片网格
│   ├─ 5 Hub 编排器专区
│   └─ Skill 详情抽屉 (/catalog/:name)
│
├─ 🔗 业务连廊 (/workflows)
│   ├─ 四大业务链路入口
│   ├─ 链路可视化 (节点 + 依赖)
│   ├─ 路由规则解释器
│   └─ 链路详情 + 执行入口 (/workflows/:id)
│
├─ 📊 知识图谱 (/graph)
│   ├─ 全量图谱可视化 (71 节点 / 84 边)
│   ├─ 按领域子图筛选
│   ├─ 依赖关系高亮
│   └─ 节点详情弹出
│
├─ 🔍 诊断中心 (/diagnostic)
│   ├─ Skill 质量评分仪表盘
│   ├─ 问题分布 (Error/Warning/Info)
│   ├─ 批量评估报告
│   └─ 一键优化入口
│
├─ 🗺️ 星链路线图 (/roadmap)
│   ├─ 能力建设三阶段
│   ├─ Skill 生态扩展规划
│   └─ 里程碑与风险
│
├─ 📋 生态报告 (/ecosystem-report)
│   ├─ 81 Skill 生态全景
│   ├─ 质量分布雷达图
│   ├─ 域覆盖分析
│   └─ 改进建议队列
│
└─ 💬 链上对话 (/chat) [Phase 2]
    ├─ 意图识别与路由
    ├─ Skill 推荐
    └─ 对话式工作流创建
```

### 3.2 导航结构

```
Topbar (固定, 52px)
├─ Logo: "路特星链" + 星链 icon
├─ 全局搜索 (Cmd+K)
├─ 侧栏折叠按钮 (移动端)
└─ Auth Widget

Sidebar (220px, 可折叠)
├─ 📍 主导航
│   ├─ 🏠 首页
│   ├─ 🌐 星链广场
│   ├─ 🔗 业务连廊
│   ├─ 📊 知识图谱
│   ├─ 🔍 诊断中心
│   ├─ 🗺️ 星链路线图
│   └─ 📋 生态报告
└─ ⚡ 快捷操作
    ├─ 创建 Skill
    ├─ 评估 Skill
    └─ 批量优化
```

---

## 4. 全局框架设计

### 4.1 布局模板

```
┌──────────────────────────────────────────────────────┐
│ Topbar (52px)                                         │
│ [☰] [路特星链]  [🔍 全局搜索........] [CTA] [登录]    │
├─────────┬────────────────────────────────────────────┤
│ Sidebar │ Content Area                                │
│ 220px   │ flex-grow                                    │
│         │                                              │
│ 主导航   │ ┌─ Page Title ──────────────────────────┐  │
│ ·首页   │ │ Page-specific content blocks           │  │
│ ·广场   │ │                                         │  │
│ ·连廊   │ │                                         │  │
│ ·图谱   │ │                                         │  │
│ ·诊断   │ │                                         │  │
│ ·路线图 │ │                                         │  │
│ ·报告   │ │                                         │  │
│         │ └────────────────────────────────────────┘  │
│ 快捷操作 │                                              │
│ ·创建   │                                              │
│ ·评估   │                                              │
│ ·优化   │                                              │
└─────────┴────────────────────────────────────────────┘
```

### 4.2 响应式断点

| 断点 | 宽度 | 布局行为 |
|------|------|---------|
| Mobile | < 768px | 侧栏变 overlay，单列内容 |
| Tablet | 768-1024px | 侧栏折叠，两列卡片 |
| Desktop | > 1024px | 完整布局，三列卡片 |

### 4.3 全局交互

- **全局搜索** (Cmd+K): 模态搜索框，搜索 Skill 名称/描述/触发词，选中后跳转详情
- **侧栏高亮**: 当前页面路由高亮 active 状态
- **面包屑**: Page Title 下方显示 breadcrumb
- **加载状态**: 骨架屏 (skeleton) 替代 spinner

---

## 5. 页面详细设计

---

### 5.1 首页 (/)

**设计目标**: 15 秒内传达"这是 AI Skill 操作系统"的认知，让不同角色快速找到入口。

#### 5.1.1 布局结构

```
┌─────────────────────────────────────────────────────┐
│ SECTION: Hero                                        │
│ ┌─────────────────────────────────────────────────┐ │
│ │ [Badge] 81 Skills · 5 Hubs · 48 路由规则         │ │
│ │                                                  │ │
│ │ <h1> 让每一个业务问题上链解决                     │ │
│ │      提效业务 · 替代业务                         │ │
│ │                                                  │ │
│ │ <p.lead> 路特星链是 AI Agent Skill 操作系统——    │ │
│ │ 从业务问题出发，通过可追溯的 Skill 链路，          │ │
│ │ 直达可执行的业务决策和自动化动作。                │ │
│ │                                                  │ │
│ │ [主CTA: 探索星链广场 →] [次CTA: 开始业务诊断 →]   │ │
│ │                                                  │ │
│ │ 快捷入口: [选品决策] [上市增长] [运营优化] [供应链]│ │
│ │           [Skill创建] [知识工程]                  │ │
│ └─────────────────────────────────────────────────┘ │
├─────────────────────────────────────────────────────┤
│ SECTION: Role Tabs                                   │
│ [业务负责人] [Skill 创建者] [运营经理] [技术决策层]    │
├─────────────────────────────────────────────────────┤
│ TAB CONTENT (根据选中角色切换)                       │
│                                                      │
│ Tab 1 - 业务负责人:                                  │
│   四个核心链路卡片 + 各链路 ROI 预估                  │
│                                                      │
│ Tab 2 - Skill 创建者:                                │
│   创建流程概览 + 热门模板 + 最近创建的 Skill           │
│                                                      │
│ Tab 3 - 运营经理:                                    │
│   运营诊断卡片 (12 张问题 → Skill 映射)               │
│                                                      │
│ Tab 4 - 技术决策层:                                  │
│   能力路线图预览 + 生态健康度 + 对比竞品               │
├─────────────────────────────────────────────────────┤
│ SECTION: 六域能力总览                                │
│ ┌──────┬──────┬──────┐                             │
│ │ 选品 │ 上市 │ 运营 │  <- 每卡片: 域名 + Skill数   │
│ │ 决策 │ 增长 │ 优化 │      + 核心Hub + 快速入口    │
│ ├──────┼──────┼──────┤                             │
│ │ 供应 │ 品牌 │ Skill│                             │
│ │ 链控 │ 营销 │ 创建 │                             │
│ └──────┴──────┴──────┘                             │
├─────────────────────────────────────────────────────┤
│ SECTION: 实时数据                                    │
│ [81 Skills] [5 Hubs] [48 Routes] [4 Workflows]       │
├─────────────────────────────────────────────────────┤
│ SECTION: 最新动态                                    │
│ 最近创建/更新的 Skill · 最新评估报告 · 生态变化        │
└─────────────────────────────────────────────────────┘
```

#### 5.1.2 Hero 区域内容打包

**Badge 文案**: `81 个生产级 Agent Skill · 5 大业务 Hub · 48 条智能路由规则`

**Title**: `让每一个业务问题上链解决`
**Subtitle**: `提效业务 · 替代业务`

**Lead 文案 (2-3 句)**:
"路特星链是 AI Agent Skill 操作系统。从选品决策到供应链控制，从品牌营销到知识工程——每一个业务问题都有一条可追溯、可验证、可优化的 Skill 链路。不是数据看板，不是文件目录，是让业务自动运转的决策引擎。"

**主 CTA 按钮**: `探索星链广场 →` (链接到 /catalog)
**副 CTA 按钮**: `开始业务诊断 →` (链接到 /workflows)

**六枚快捷胶囊** (pill buttons):
- `选品决策` — 颜色: #3A8B5A (signal-green)
- `上市增长` — 颜色: #B68A35 (brass-gold)
- `运营优化` — 颜色: #4BA3B7 (route-cyan)
- `供应链` — 颜色: #17324D (harbor-blue)
- `Skill 创建` — 颜色: #111827 (ink-navy)
- `知识工程` — 颜色: #59616D (storm-gray)

#### 5.1.3 角色 Tab 详细内容

**Tab 1: 业务负责人** (`business-leader`)

四个核心链路卡片，每个卡片包含:
- 链路名称 + 图标
- 一句话描述
- 涉及的 Skill 数量
- 入口 Skill
- ROI 描述文字
- "进入链路 →" 按钮

```
卡片 1: 选品决策链
  图标: 🔍
  标题: 从品类到 Go/No-Go
  描述: Sorftime 数据 → 选品矩阵 → JTBD 验证 → 市场可行性裁决
  涉及: 6 个核心 Skills
  入口: da-amazon-sorftime-research
  ROI: "选品决策周期从 14 天缩短到 2 天"

卡片 2: 上市增长链
  图标: 🚀
  ...
卡片 3: 运营优化链
  图标: ⚡
  ...
卡片 4: 供应链控制链
  图标: 📦
  ...
```

**Tab 2: Skill 创建者** (`skill-creator`)

- 创建流程可视化: 10 步流程图 (Phase 0 → Phase 9)
- 模板快速入口: minimal / standard / complex 三选一卡片
- 最近创建 Skill 列表 (mock 数据)

**Tab 3: 运营经理** (`operator`)

12 张运营诊断卡片 (与 paper2skills 同款布局):
```
卡片: 提升广告 ROI / 归因准确性    → 路由至: so-amazon-ppc-analyzer
卡片: FBA 库存健康 / 头程优化      → 路由至: scm-inventory-forecaster
卡片: 竞品差评 → 新品机会挖掘      → 路由至: cbec-customer-voice-analyzer
卡片: 分析用户评价 / 发现产品痛点  → 路由至: da-voc-sentiment-analyzer
卡片: 评估新品 / 新市场机会        → 路由至: pp-product-research-matrix
卡片: 动态定价优化                → 路由至: ecom-platform-price-monitor
...共 12 张
```

**Tab 4: 技术决策层** (`tech-leader`)

- 能力路线图三阶段预览 (小卡片版)
- 生态健康度指标: 质量分分布 / domain 覆盖 / complexity 分布
- 竞品对比表 (路特星链 vs 纯咨询 vs SaaS 工具)

#### 5.1.4 六域能力总览

六张能力卡片，用 3x2 网格:

| 域 | 名称 | Skill 数量 | Hub | 颜色 |
|----|------|-----------|-----|------|
| 选品决策 | Product Selection | 15 | ecom-main-hub | signal-green |
| 上市增长 | GTM & Growth | 13 | mkt-main-hub | brass-gold |
| 运营优化 | Operations | 11 | seo-main-hub | route-cyan |
| 供应链 | Supply Chain | 5 | scm-main-hub | harbor-blue |
| 品牌营销 | Brand Marketing | 10 | mkt-main-hub | customs-red |
| Skill 工程 | Skill Engineering | 6 | lute-skills-creator | ink-navy |

每张卡片:
- 区域底色 + 领域名称
- Skill 数量大数字
- 核心 Hub 名称
- 3 个代表 Skills 标签
- "进入领域 →" 链接

#### 5.1.5 数据来源 (后端)

| 数据 | 来源 |
|------|------|
| Skill 总数 | `layout/skills_structure.csv` 行数 |
| 领域分布 | CSV `business_domain` 列 GROUP BY |
| 复杂度分布 | CSV `complexity` 列聚合 |
| Hub 列表 | CSV `tech_type = 'Orchestrator'` 筛选 |
| 路由规则数 | `layout/routing_rules.yaml` stats.total_rules |
| 链路信息 | `docs/product/product-prd-cross-border-growth-os-stable.md` 硬编码 |

API: `GET /api/home/stats`
API: `GET /api/home/domains`

---

### 5.2 星链广场 (/catalog)

**设计目标**: 用户能快速搜索、筛选并找到需要的 Skill，理解其输入输出，并加入工作流。

#### 5.2.1 布局结构

```
┌─────────────────────────────────────────────────────┐
│ 星链广场                                            │
│ 81 个生产级 Agent Skill，按业务域、技术类型、复杂度可 │
│ 搜索筛选。每个 Skill 都是可执行的业务能力单元。      │
├─────────────────────────────────────────────────────┤
│ [🔍 搜索 Skill 名称/描述/触发词...]                  │
│                                                      │
│ 业务域: [全部] [跨境电商] [知识工程] [Skill管理]       │
│          [开发工具] [文档处理] [数据分析]              │
│                                                      │
│ 技术类型: [全部] [Orchestrator] [Analyzer] [Marketing]│
│           [BusinessAnalytics] [SEO] ...               │
│                                                      │
│ 复杂度: [全部] [minimal] [standard] [complex]         │
│                                                      │
│ 模型兼容: [Claude] [Kimi] [Cursor] [GPT] [MiniMax]    │
├─────────────────────────────────────────────────────┤
│ Hub 编排器专区 (5 cards, highlighted)                │
│ ┌──────────┬──────────┬──────────┬──────────┬──────┐ │
│ │ecom-main │mkt-main  │scm-main  │seo-main  │lute- │ │
│ │  -hub    │  -hub    │  -hub    │  -hub    │skills│ │
│ │          │          │          │          │-creat│ │
│ └──────────┴──────────┴──────────┴──────────┴──────┘ │
├─────────────────────────────────────────────────────┤
│ Skill 卡片网格 (3 cols desktop / 2 tablet / 1 mobile) │
│ ┌──────────┬──────────┬──────────┐                   │
│ │Skill Card│Skill Card│Skill Card│  × N              │
│ │          │          │          │                   │
│ └──────────┴──────────┴──────────┘                   │
│                                                      │
│ [分页 / 无限滚动]                                     │
└─────────────────────────────────────────────────────┘
```

#### 5.2.2 Skill Card 组件规格

```
┌──────────────────────────────────────┐
│ ┌─ Domain Badge ──┐  Complexity Badge│
│ │ 跨境电商          │  standard       │
│ └──────────────────┴─────────────────┘
│                                       │
│ [Icon 40x40]  Skill Name              │
│               (bold, 15px)             │
│                                       │
│ 一句话描述 (12px, muted, 2 lines)     │
│ "从真实生活场景中发现新产品机会..."     │
│                                       │
│ 技术类型标签: [ScenarioScout] [跨境电商]│
│                                       │
│ 关联 Skills: +2 related              │
│                                       │
│ ┌──── Quick Tip ────────────────────┐ │
│ │ 传入身份迁移节点自动发现场景机会    │ │
│ └───────────────────────────────────┘ │
│                                       │
│ 输入: 产品信息 | 受众画像             │
│ 输出: 场景机会 | 产品方向             │
│                                       │
│ 兼容: [Claude] [Kimi] [Cursor]        │
│                                       │
│ [查看详情 →]  [加入工作流 +]           │
└──────────────────────────────────────┘
```

卡片规格:
- 宽度: 按 grid 自适应 (min-width 320px)
- 高度: auto, 约 280-320px
- 圆角: `--r-xl` (10px)
- 边框: 1px `--line`
- 背景: `--panel` (白色)
- hover: 阴影提升 + 边框变 accent 色

#### 5.2.3 筛选交互

- **搜索框**: 防抖 300ms，搜索 name + description + quick_tip 字段
- **筛选标签**: 多选，横向排列，选中高亮 accent 色
- **筛选结果计数**: "显示 15/81 个 Skill"
- **空状态**: "未找到匹配的 Skill，试试其他关键词" + 推荐热门 Skill
- **排序**: 默认按名称字母序，可选按复杂度/业务域

#### 5.2.4 Hub 编排器专区

5 个 Hub Skill 以特殊卡片样式展示——比其他卡片更大、带 highlight 边框:
- `ecom-main-hub`: 电商数据分析总协调器
- `mkt-main-hub`: 营销技能包总协调器
- `scm-main-hub`: 供应链智能体矩阵总协调器
- `seo-main-hub`: SEO/GEO 优化总协调器
- `lute-skills-creator`: Skill 创建工具

每个 Hub 卡片额外显示:
- 管理的子 Skill 数量
- 路由规则数量
- "编排工作流 →" 按钮

#### 5.2.5 Skill 详情页 (/catalog/:name)

点击 Skill 卡片或 Hub 卡片后展开的详情:

```
┌────────────────────────────────────────────────────┐
│ ← 返回星链广场                                      │
│                                                     │
│ [业务域标签] [技术类型] [复杂度] [兼容性]             │
│                                                     │
│ Skill Name (h1, 28px)                               │
│ 版本 v1.0.0                                         │
│                                                     │
│ 核心功能描述 (lead, 16px)                            │
│ "本 Skill 的唯一职责：..."                          │
│                                                     │
│ ─────── 详情 Tabs ───────                           │
│ [概览] [输入输出] [路由规则] [关联Skill] [使用方法]    │
│                                                     │
├─ Tab: 概览 ─────────────────────────────────────────┤
│ 完整 description                                    │
│ 使用场景 / 不适合场景                                │
│ 快速调用建议 (quick_tip)                             │
│                                                     │
├─ Tab: 输入输出 ─────────────────────────────────────┤
│ 表格: 输入项 | 类型 | 必需 | 说明                    │
│ 表格: 输出项 | 类型 | 说明                           │
│                                                     │
├─ Tab: 路由规则 ─────────────────────────────────────┤
│ 作为 from: 引导到哪些 Skill (列表)                   │
│ 作为 to: 由哪些 Skill 引导而来 (列表)                │
│ 路由条件 + 阈值 + 优先级                             │
│                                                     │
├─ Tab: 关联Skill ────────────────────────────────────┤
│ related_skills 列表 (每个带链接)                     │
│                                                     │
├─ Tab: 使用方法 ─────────────────────────────────────┤
│ quick_tip 展开 + examples 引用                       │
│ 模型兼容性详情                                      │
│                                                     │
├─────────────────────────────────────────────────────┤
│ 操作按钮:                                           │
│ [加入工作流 +]  [在连廊中查看 →]                     │
└─────────────────────────────────────────────────────┘
```

#### 5.2.6 数据来源

| 数据 | 来源 |
|------|------|
| Skill 列表 | `GET /api/skills` (从 CSV + YAML 索引读取) |
| Skill 详情 | `GET /api/skills/:name` (读取 SKILL.md frontmatter + CSV) |
| Hub 列表 | 按 `tech_type = 'Orchestrator'` 筛选 |
| 筛选选项 | 从 CSV 字段去重获取 |

---

### 5.3 业务连廊 (/workflows)

**设计目标**: 用户从业务目标出发，看到系统推荐的工作流链路，理解每步依赖关系，并开始执行。

#### 5.3.1 布局结构

```
┌─────────────────────────────────────────────────────┐
│ 业务连廊                                            │
│ 从业务目标到执行动作的完整决策链路。选择一条链路，    │
│ 系统展示每个节点的依赖关系和必需输入。              │
├─────────────────────────────────────────────────────┤
│ 四条核心链路入口 (大卡片, 2x2 grid)                  │
│ ┌──────────────────┬──────────────────┐            │
│ │ 选品决策链        │ 上市增长链        │            │
│ │ 🔍                │ 🚀                │            │
│ │ 品类探索→机会评估  │ GTM策略→内容发布   │            │
│ │ →JTBD验证→裁决    │ →外联→GEO优化      │            │
│ │ 6 Skills · 8 Routes│ 7 Skills · 10 Routes│          │
│ │ [进入链路 →]      │ [进入链路 →]      │            │
│ ├──────────────────┼──────────────────┤            │
│ │ 运营优化链        │ 供应链控制链      │            │
│ │ ⚡                │ 📦                │            │
│ │ 数据复盘→Listing  │ 销量→库存预测     │            │
│ │ →PPC→竞品监控     │ →供应商评估→物流   │            │
│ │ 7 Skills · 8 Routes│ 5 Skills · 5 Routes│          │
│ │ [进入链路 →]      │ [进入链路 →]      │            │
│ └──────────────────┴──────────────────┘            │
├─────────────────────────────────────────────────────┤
│ 链路详细视图 (选择链路后展开)                        │
│                                                     │
│ ┌─ 链路: 选品决策链 ──────────────────────────────┐ │
│ │                                                   │ │
│ │ [节点图 / 流程图视图]                              │ │
│ │                                                   │ │
│ │  DAS ────[CBEC_R001]──→ PRM ──[CBEC_R002]──→ PJA  │ │
│ │  │                       ↑                       │ │
│ │  └──[CBEC_R020]──→ CPS   │  DVA ──[CBEC_R004]──→  │ │
│ │                           │                       │ │
│ │  图例: ● hard dep  ─ soft dep  ═ parallel         │ │
│ │                                                   │ │
│ │ ┌─ 节点信息 ───────────────────────────────────┐ │ │
│ │ │ 点击节点查看: Skill名称 / 输入要求 / 输出承诺  │ │ │
│ │ └──────────────────────────────────────────────┘ │ │
│ │                                                   │ │
│ │ ┌─ 缺失输入提示 ───────────────────────────────┐ │ │
│ │ │ ⚠ 需要上传 Sorftime CSV 才能开始              │ │ │
│ │ │ ⚠ 需要提供目标市场信息                        │ │ │
│ │ │ ✅ ASIN 列表已就绪                             │ │ │
│ │ └──────────────────────────────────────────────┘ │ │
│ │                                                   │ │
│ │ [上传数据] [填写上下文] [启动执行 →]               │ │
│ └─────────────────────────────────────────────────┘ │
└─────────────────────────────────────────────────────┘
```

#### 5.3.2 流程图组件

使用 React Flow 或自定义 SVG 渲染:

- **节点类型**:
  - 数据洞察节点 (圆角矩形 + 数据芯片icon): 如 `da-amazon-sorftime-research`
  - 产品企划节点 (方形 + 裁决印章): 如 `pp-product-research-matrix`
  - 销售运营节点 (KPI 卡片icon): 如 `so-amazon-listing-optimizer`
  - 品牌营销节点 (内容资产卡片icon): 如 `bm-marketing-content-suite`
  - 供应链节点 (时间轴icon): 如 `scm-inventory-forecaster`
  - GTM 节点 (路线图icon): 如 `gtm-gtm-strategy-planner`
  - Hub 节点 (六边形, 特殊形状): 如 `ecom-main-hub`

- **边样式**:
  - hard dependency: 实线, 2px, `--ink`
  - soft dependency: 虚线, 1.5px, `--muted`
  - parallel: 点线, 1px, `--route-cyan`
  - 带标签: 显示 `rule_id` + `threshold`

- **布局**: 从左到右有向图 (DAG)，自动布局算法 (dagre)

#### 5.3.3 节点详情弹出 (Popover)

点击节点后右侧或弹出显示:
- Skill 名称 (链接到 /catalog/:name)
- 在链路中的角色
- 上游依赖 (from)
- 下游依赖 (to)
- 路由条件
- 输入要求和当前状态
- 输出承诺

#### 5.3.4 数据来源

| 数据 | 来源 |
|------|------|
| 四条主链路 | `docs/product/product-prd-cross-border-growth-os-stable.md` 硬编码 + 路由规则补充 |
| 节点信息 | CSV + YAML 索引 |
| 路由规则 | `layout/routing_rules.yaml` 完整解析 |
| 边定义 | routing_rules + 图谱 CSV |
| 输入检查 | 从 CSV `input` 列解析 |

API: `GET /api/workflows` (返回 4 条链路模板)
API: `GET /api/workflows/:id` (返回链路详情 + 节点 + 边)
API: `POST /api/route-intent` (根据用户目标返回推荐链路)

---

### 5.4 知识图谱 (/graph)

**设计目标**: 用户能可视化浏览 71 个 Skill 节点和 84 条依赖关系，按领域筛选，理解能力网络结构。

#### 5.4.1 布局结构

```
┌─────────────────────────────────────────────────────┐
│ 知识图谱                                            │
│ 71 节点 · 84 条依赖关系 · 48 条路由规则              │
├─────────────────────────────────────────────────────┤
│ ┌─ 过滤器 ───────────────────────────────────────┐ │
│ │ 领域: [全部] [跨境电商] [知识工程] [Skill管理]...│ │
│ │ 类型: [全部] [Orchestrator] [Analyzer]...       │ │
│ │ 显示: ☑ Hub节点 ☑ 叶节点 ☑ 路由边              │ │
│ │ 搜索节点: [输入Skill名称...]                     │ │
│ └────────────────────────────────────────────────┘ │
├──────────────────────┬──────────────────────────────┤
│                      │  选中节点详情                  │
│   图谱主视图          │  ┌────────────────────────┐ │
│   (全屏 SVG/Canvas)  │  │ Skill Name             │ │
│                      │  │ Domain · TechType       │ │
│    [节点...边...]    │  │ Complexity             │ │
│                      │  │                        │ │
│                      │  │ 入度: 3  出度: 2       │ │
│                      │  │ 关联Skills列表          │ │
│                      │  │                        │ │
│                      │  │ [查看详情 →]            │ │
│                      │  └────────────────────────┘ │ │
├──────────────────────┴──────────────────────────────┤
│ 图例: ● Orchestrator  ■ Analyzer  ▲ Marketing       │
│       ◆ DataAnalytics  ▼ ...                        │
│                                                     │
│ 统计: 显示节点数 / 边数 / 选中域覆盖                  │
└─────────────────────────────────────────────────────┘
```

#### 5.4.2 图谱技术方案

使用 **D3.js force simulation** 或 **React Flow**：
- 初始布局: force-directed, 按领域分组
- 节点大小: 按出度 + 入度 (Hub 节点更大)
- 节点颜色: 按 tech_type 着色
- 边颜色: hard = 深色, soft = 浅色, route = 青色
- 交互: 拖拽节点 / 缩放 / hover 高亮关联 / click 选中
- 性能: 71 节点以下使用 DOM 节点，超过后切 Canvas

#### 5.4.3 领域子图模式

选择特定领域后:
- 只显示该领域的节点
- 保留连接到其他领域节点的边 (半透明)
- 统计信息更新

#### 5.4.4 数据来源

| 数据 | 来源 |
|------|------|
| 节点列表 | `layout/skills_master_index.yaml` |
| 边列表 | `layout/graph-testing/graph-edge-map-normalized.csv` |
| 路由边 | `layout/routing_rules.yaml` |
| 节点坐标 | D3 layout 计算 (不需要预存) |

API: `GET /api/graph`
API: `GET /api/graph?domain={domain}`

---

### 5.5 诊断中心 (/diagnostic)

**设计目标**: 展示 Skill 生态的质量健康状况，支持批量评估，引导优化。

#### 5.5.1 布局结构

```
┌─────────────────────────────────────────────────────┐
│ 诊断中心                                            │
│ 基于六维度评估体系 (Schema合规 20% + Frontmatter 25% │
│  + Body 30% + 方法论 15% + 质量门槛 10% + 目录 5%)    │
├─────────────────────────────────────────────────────┤
│ 顶部 KPI 卡片行                                      │
│ ┌────────┬────────┬────────┬────────┐              │
│ │总Skills│ 平均分 │ ≥85分  │ 问题数  │              │
│ │  81    │  87.3  │  72/81 │   23   │              │
│ └────────┴────────┴────────┴────────┘              │
├─────────────────────────────────────────────────────┤
│ 问题分布 (3 列)                                      │
│ ┌──────────┬──────────┬──────────┐                 │
│ │ ❌ Error │ ⚠ Warning│ ℹ Info   │                 │
│ │    0     │    12     │    11    │                 │
│ │ (已全部  │ [查看列表]│ [查看列表]│                 │
│ │  修复)   │           │          │                 │
│ └──────────┴──────────┴──────────┘                 │
├─────────────────────────────────────────────────────┤
│ 质量分布雷达图                                       │
│ [六维度雷达图，显示当前生态各维度平均分 vs 目标]      │
├─────────────────────────────────────────────────────┤
│ 需要关注的 Skill 列表                                │
│ ┌────────────────────────────────────────────────┐ │
│ │ Skill Name        │ Score │ Issues │ Action     │ │
│ │ cbec-xxx          │  72   │ 3 warn │ [优化 →]   │ │
│ │ ...                                             │ │
│ └────────────────────────────────────────────────┘ │
├─────────────────────────────────────────────────────┤
│ [批量评估所有 Skill] [批量优化] [下载评估报告]        │
└─────────────────────────────────────────────────────┘
```

#### 5.5.2 数据来源

- 评估数据: 优先使用 `docs/skill-doctor-batch-report-current.md` 中的历史数据
- 实时评估: 调用 `lute-skills-eval` 生成新报告
- 默认显示静态快照 + "刷新评估" 按钮触发重新计算

API: `GET /api/diagnostics/summary`
API: `POST /api/diagnostics/eval-all` (触发批量评估)

---

### 5.6 星链路线图 (/roadmap)

**设计目标**: 展示 Skill 生态演进路线和里程碑，说服决策层投入。

#### 5.6.1 布局结构

参考 paper2skills 的 AI 路线图页面风格:

```
┌─────────────────────────────────────────────────────┐
│ 星链路线图                                          │
│ 让每一个业务问题上链解决——路特星链的能力建设路线图    │
├─────────────────────────────────────────────────────┤
│ 三阶段时间轴                                         │
│                                                     │
│ Phase 1: 基础能力 (已完成)                            │
│ ┌──────────────────────────────────────────────┐   │
│ │ ✅ 81 个生产级 Skill 入库                      │   │
│ │ ✅ 5 大 Hub 编排器                            │   │
│ │ ✅ Universal Skill Schema v1.1.0              │   │
│ │ ✅ 六维评估体系 + 自动优化                      │   │
│ │ ✅ 48 条路由规则                               │   │
│ │ ✅ 71 节点知识图谱                             │   │
│ │ ✅ Iron Law Testing 标准化                    │   │
│ └──────────────────────────────────────────────┘   │
│                                                     │
│ Phase 2: 产品化 (进行中)                              │
│ ┌──────────────────────────────────────────────┐   │
│ │ 🔨 路特星链 Web 平台上线                       │   │
│ │ 🔨 SkillRunner 执行引擎 (先接入 3 个本地脚本)   │   │
│ │ 🔨 Workspace + WorkflowRun 数据持久化          │   │
│ │ 🔨 用户认证与权限                              │   │
│ │ 🔨 链上对话 (意图路由 + Skill 推荐)             │   │
│ │ 📋 批量评估 + 诊断中心                         │   │
│ └──────────────────────────────────────────────┘   │
│                                                     │
│ Phase 3: 生态化 (规划中)                              │
│ ┌──────────────────────────────────────────────┐   │
│ │ 📋 外部 API 适配器 (Amazon/Reddit/YouTube)     │   │
│ │ 📋 多租户 + 团队协作                           │   │
│ │ 📋 Skill 市场 (第三方 Skill 发布/安装)          │   │
│ │ 📋 自动触发 (定时巡检 + 异常自动执行)           │   │
│ │ 📋 私有数据连接器                              │   │
│ └──────────────────────────────────────────────┘   │
├─────────────────────────────────────────────────────┤
│ 能力覆盖热力图                                       │
│ [各业务域 × 各技术类型的覆盖矩阵]                     │
└─────────────────────────────────────────────────────┘
```

---

### 5.7 生态报告 (/ecosystem-report)

**设计目标**: 提供一个可下载/可分享的 Skill 生态全景报告。

#### 5.7.1 布局结构

```
┌─────────────────────────────────────────────────────┐
│ 生态报告 · 路特星链                                  │
│ 生成时间: 2026-06-28                                 │
├─────────────────────────────────────────────────────┤
│ 1. 生态全景                                          │
│    - Skills 总览 (数量/域分布/复杂度分布)              │
│    - 质量健康度 (评分分布直方图)                      │
│    - 兼容性覆盖 (5 模型支持情况)                      │
│                                                     │
│ 2. 领域深度分析                                      │
│    - 跨境电商 64 Skills: 12 个子域覆盖                │
│    - 知识工程 5 Skills: 完整 Pipeline 覆盖            │
│    - Skill 管理 5 Skills: 创建→评估→优化→医生→管理   │
│    - ...                                            │
│                                                     │
│ 3. 工作流效力                                        │
│    - 4 条主链路 100% 图谱测试通过                     │
│    - 48 条路由规则: 0 断裂依赖                        │
│    - 异常恢复 100% 成功率                             │
│                                                     │
│ 4. 改进建议                                          │
│    - 按优先级排列的优化队列                           │
│    - 高影响力低成本的 Quick Wins                     │
│                                                     │
│ [下载 PDF] [分享链接]                                 │
└─────────────────────────────────────────────────────┘
```

---

### 5.8 链上对话 (/chat) [Phase 2]

**设计目标**: 用户通过自然语言表达业务需求，系统自动路由到合适的 Skill 并返回建议。

```
┌─────────────────────────────────────────────────────┐
│ 链上对话                                            │
│ 对路特星链说出你的业务需求，AI 自动匹配合适的 Skill   │
├─────────────────────────────────────────────────────┤
│ ┌─ 对话区 ───────────────────────────────────────┐ │
│ │                                                 │ │
│ │  用户: 我想分析一下母婴品类在 Amazon 上的机会     │ │
│ │                                                 │ │
│ │  星链: 我理解你需要进行选品分析。推荐以下链路:    │ │
│ │       选品决策链 (6 skills, 8 routes)           │ │
│ │                                                 │ │
│ │       推荐入口 Skill:                            │ │
│ │       ┌─ da-amazon-sorftime-research ────────┐  │ │
│ │       │ Sorftime 数据驱动的选品分析             │  │ │
│ │       │ [查看详情] [开始执行]                   │  │ │
│ │       └──────────────────────────────────────┘  │ │
│ │                                                 │ │
│ │       你是否有 Sorftime 数据或 ASIN 列表?        │ │
│ │                                                 │ │
│ └─────────────────────────────────────────────────┘ │
│ [输入你的业务需求...] [发送]                          │
└─────────────────────────────────────────────────────┘
```

核心逻辑: 将用户输入 → RoutingService → 匹配路由规则 → 返回推荐链路

---

## 6. 设计系统

### 6.1 色彩系统

参考 paper2skills 的 Smartisan + Linear 风格，调整为路特星链的品牌色彩：

```css
:root {
  /* 背景系统 */
  --bg:          #F6F6F6;       /* 主背景 (浅灰) */
  --panel:       #FFFFFF;       /* 卡片/面板 */
  --panel-2:     #F3F3F3;       /* 次级面板 */

  /* 文字系统 */
  --ink:         #111827;       /* 主文字 (星链黑) */
  --ink-2:       #374151;       /* 次级文字 */
  --muted:       #6B7280;       /* 辅助文字 */

  /* 品牌色 — 路特星链深空蓝 */
  --accent:      #1E40AF;       /* 主品牌色 (深空蓝) */
  --accent-dark: #1E3A8A;       /* 深色变体 */
  --accent-light:#EFF6FF;       /* 浅色背景 */
  --accent2:     #0F172A;       /* 极深蓝 (侧栏) */

  /* 功能色 */
  --route-cyan:  #0891B2;       /* 链路/路由 */
  --signal-green:#059669;       /* 成功/Go */
  --brass-gold:  #B68A35;       /* 推荐/机会 */
  --customs-red: #DC2626;       /* 风险/No-Go */
  --storm-gray:  #64748B;       /* 中性 */

  /* 语义色 */
  --phase-1: #059669;           /* 已完成 */
  --phase-2: #1E40AF;           /* 进行中 */
  --phase-3: #64748B;           /* 规划中 */

  /* 侧栏导航 */
  --nav-bg:         #0F172A;
  --nav-text:       #94A3B8;
  --nav-text-hover: #E2E8F0;
  --nav-active-bg:  rgba(30,64,175,0.2);
  --nav-active-text:#FFFFFF;
  --nav-highlight:  #3B82F6;

  /* 圆角系统 */
  --r-xs:  2px;
  --r-sm:  4px;
  --r-md:  6px;
  --r-lg:  8px;
  --r-xl:  10px;
  --r-2xl: 12px;
  --r-full: 999px;

  /* 阴影 */
  --shadow-sm: 0 1px 3px rgba(0,0,0,0.06), 0 1px 2px rgba(0,0,0,0.04);
  --shadow-md: 0 4px 6px rgba(0,0,0,0.05), 0 2px 4px rgba(0,0,0,0.04);
  --shadow-lg: 0 10px 15px rgba(0,0,0,0.08), 0 4px 6px rgba(0,0,0,0.04);

  /* 布局 */
  --topbar-height: 52px;
  --sidebar-w: 220px;
}
```

### 6.2 字体系统

```css
/* 正文字体 - 中文优化 */
--font-sans: "PingFang SC", "Microsoft YaHei", "Noto Sans SC", system-ui, -apple-system, sans-serif;

/* 数据/表格字体 */
--font-data: "SF Mono", "JetBrains Mono", "Cascadia Code", monospace;

/* 字号 */
--text-xs: 11px; --text-sm: 12px; --text-base: 14px;
--text-md: 15px; --text-lg: 18px; --text-xl: 22px;
--text-2xl: 28px; --text-3xl: 36px;
```

### 6.3 组件通用规范

| 组件 | 圆角 | 阴影 | 边框 | 其他 |
|------|------|------|------|------|
| 卡片 | r-xl | shadow-sm | 1px solid `--line` | hover: shadow-md + border accent |
| 按钮 Primary | r-lg | none | none | bg accent, text white, hover darken 10% |
| 按钮 Secondary | r-lg | none | 1.5px solid `--line` | bg transparent, hover bg accent-light |
| 输入框 | r-lg | none | 1px solid `--line` | focus: border accent, ring 2px accent-light |
| 标签 Pill | r-full | none | none | bg panel-2, text muted, 内边距 3px 10px |
| 侧栏链接 | r-md | none | none | hover bg nav-active-bg |
| 骨架屏 | r-md | none | none | bg panel-2, animate pulse |

### 6.4 图标系统

使用 **Lucide Icons** (轻量、MIT 许可):
- 导航: `Home`, `Grid3X3`, `GitBranch`, `GitFork`, `Stethoscope`, `Map`, `FileText`
- 操作: `Search`, `Plus`, `ArrowRight`, `Download`, `Share2`
- 状态: `CheckCircle2`, `AlertTriangle`, `Info`, `XCircle`
- 业务: `Package`, `Truck`, `ShoppingCart`, `BarChart3`, `Target`

---

## 7. 后端 API 设计

### 7.1 API 端点完整列表

```
# 首页数据
GET    /api/home/stats                    # 首页统计数据
GET    /api/home/domains                  # 六域能力数据

# Skill Catalog
GET    /api/skills                        # Skill 列表 (支持 search, domain, tech_type, complexity, compatibility 参数)
GET    /api/skills/:name                  # Skill 详情
GET    /api/skills/hubs                   # Hub 编排器列表

# Workflow Chains
GET    /api/workflows                     # 四条主工作流模板列表
GET    /api/workflows/:id                 # 工作流详情 (节点 + 边)
POST   /api/route-intent                  # 根据用户意图推荐链路

# Knowledge Graph
GET    /api/graph                         # 图谱数据 (节点 + 边)
GET    /api/graph/node/:name              # 单节点详情

# Diagnostics
GET    /api/diagnostics/summary            # 诊断摘要
GET    /api/diagnostics/skills             # 各 Skill 评分列表
POST   /api/diagnostics/eval-all           # 触发全量评估

# Ecosystem Report
GET    /api/ecosystem-report               # 生态报告数据

# File Upload (Phase 2)
POST   /api/uploads                        # 上传 CSV/文件

# Workspace (Phase 2)
POST   /api/workspaces                     # 创建工作区
GET    /api/workspaces/:id                 # 获取工作区
POST   /api/workflow-runs                  # 创建工作流运行
GET    /api/workflow-runs/:id              # 查看运行状态
POST   /api/reports                        # 生成报告骨架
GET    /api/reports/:id                    # 查看报告
```

### 7.2 API 响应格式

统一响应格式:
```json
{
  "success": true,
  "data": { ... },
  "meta": {
    "total": 81,
    "page": 1,
    "page_size": 20
  }
}
```

错误格式:
```json
{
  "success": false,
  "error": {
    "code": "SKILL_NOT_FOUND",
    "message": "Skill 'xxx' not found",
    "details": {}
  }
}
```

### 7.3 核心 API 详细规格

#### GET /api/skills

```
Query Parameters:
  search       string   搜索关键词 (name/description/quick_tip)
  domain       string   业务域筛选 (跨境电商/知识工程/...)
  tech_type    string   技术类型筛选
  complexity   string   复杂度筛选 (minimal/standard/complex)
  page         int      页码 (default 1)
  page_size    int      每页数量 (default 20, max 50)
  sort         string   排序字段 (name/complexity/domain)
  order        string   asc/desc

Response:
{
  "success": true,
  "data": [
    {
      "name": "cbec-amazon-listing-expert",
      "business_domain": "跨境电商",
      "tech_type": "ListingOptimization",
      "description": "...",
      "core_function": "...",
      "complexity": "complex",
      "compatibility": { "claude": "native", "kimi": "native", ... },
      "quick_tip": "...",
      "ecommerce_scenarios": "...",
      "related_skills": ["cbec-customer-voice-analyzer", ...],
      "source_path": "skills/cbec-amazon-listing-expert/SKILL.md"
    }
  ],
  "meta": { "total": 81, "page": 1, "page_size": 20 }
}
```

#### GET /api/skills/:name

```
Response:
{
  "name": "cbec-amazon-listing-expert",
  "business_domain": "跨境电商",
  "tech_type": "ListingOptimization",
  "description": "...",
  "version": "2.1.0",
  "complexity": "complex",
  "compatibility": {...},
  "core_function": "...",
  "input": "...",
  "output": "...",
  "use_cases": "...",
  "related_skills": [...],
  "ecommerce_scenarios": "...",
  "quick_tip": "...",
  "dependencies": "...",
  "source_path": "skills/cbec-amazon-listing-expert/SKILL.md",
  "routing_rules_as_from": [...],
  "routing_rules_as_to": [...]
}
```

#### GET /api/workflows

```
Response:
{
  "workflows": [
    {
      "id": "product-selection",
      "name": "选品决策链",
      "description": "从品类探索到Go/No-Go裁决的完整决策链路",
      "entry_skill": "da-amazon-sorftime-research",
      "skills_count": 6,
      "routes_count": 8,
      "icon": "Search",
      "color": "#059669",
      "nodes": ["DAS", "PRM", "PJA", "CPS", "DVA", "PCI"],
      "edges": [...]
    },
    ...
  ]
}
```

#### GET /api/graph

```
Response:
{
  "nodes": [
    {
      "id": "da-amazon-sorftime-research",
      "label": "DAS",
      "domain": "跨境电商",
      "tech_type": "MarketResearch",
      "complexity": "complex",
      "in_degree": 0,
      "out_degree": 2
    },
    ...
  ],
  "edges": [
    {
      "id": "edge-1",
      "source": "da-amazon-sorftime-research",
      "target": "pp-product-research-matrix",
      "rule_id": "CBEC_R001",
      "type": "hard",
      "condition": "user_intent == 'product_selection'",
      "threshold": 0.7
    },
    ...
  ]
}
```

---

## 8. 数据模型

### 8.1 只读模型 (从仓库资产生成)

```python
# Skill (从 CSV + YAML + SKILL.md frontmatter 解析)
class SkillReadModel:
    name: str                    # kebab-case skill name
    business_domain: str         # 业务域
    tech_type: str               # 技术类型
    description: str             # 完整描述
    core_function: str           # 核心功能
    input: str                   # 输入需求
    output: str                  # 输出承诺
    use_cases: str               # 使用场景
    related_skills: list[str]    # 关联 Skill 名称列表
    ecommerce_scenarios: str     # 跨境电商映射场景
    complexity: str              # minimal | standard | complex
    dependencies: str            # 依赖信息
    compatibility: dict          # 模型兼容性
    quick_tip: str               # 快速调用建议
    version: str                 # 版本号 (from SKILL.md)
    source_path: str             # 源文件路径
    domain_color: str            # 前端用颜色 (计算字段)

# RouteRule (从 routing_rules.yaml 解析)
class RouteRuleReadModel:
    rule_id: str
    from_skill: str
    to_skill: str
    condition: str
    threshold: float
    priority: int
    fallback: str
    conflict_codes: list[str]
    description: str

# WorkflowTemplate (硬编码 + 路由规则拼装)
class WorkflowTemplate:
    id: str
    name: str
    domain: str
    description: str
    entry_skill: str
    nodes: list[str]
    edges: list[dict]
    required_inputs: list[str]
    recommended_outputs: list[str]
    skills_count: int
    routes_count: int

# GraphData (从 CSV + YAML 拼装)
class GraphData:
    nodes: list[GraphNode]
    edges: list[GraphEdge]

class GraphNode:
    id: str
    label: str
    domain: str
    tech_type: str
    complexity: str
    in_degree: int
    out_degree: int

class GraphEdge:
    id: str
    source: str
    target: str
    rule_id: str | None
    type: str  # hard | soft | route
    condition: str | None
    threshold: float | None
```

### 8.2 持久化模型 (Phase 2)

```python
# Workspace
class Workspace:
    id: UUID
    name: str
    created_at: datetime
    updated_at: datetime

# WorkflowRun
class WorkflowRun:
    id: UUID
    workspace_id: UUID
    template_id: str
    goal: str
    status: str  # draft | running | completed | failed
    created_at: datetime
    updated_at: datetime

# Job (每个 Skill 的一次执行)
class Job:
    id: UUID
    workflow_run_id: UUID
    skill_name: str
    status: str  # pending | running | completed | failed
    input_payload: dict | None
    output_payload: dict | None
    error_message: str | None

# Upload
class Upload:
    id: UUID
    workspace_id: UUID
    filename: str
    content_type: str
    storage_path: str
    parsed_schema: dict | None

# Report
class Report:
    id: UUID
    workflow_run_id: UUID
    title: str
    summary: str
    evidence: list[dict]
    actions: list[dict]
    next_recommendations: list[str]
```

---

## 9. 组件树与前端工程

### 9.1 目录结构

```
src/frontend/
├── app/
│   ├── layout.tsx              # 全局布局 (Topbar + Sidebar)
│   ├── page.tsx                # 首页 (/)
│   ├── catalog/
│   │   ├── page.tsx            # 星链广场 (/catalog)
│   │   └── [name]/
│   │       └── page.tsx        # Skill 详情 (/catalog/:name)
│   ├── workflows/
│   │   ├── page.tsx            # 业务连廊 (/workflows)
│   │   └── [id]/
│   │       └── page.tsx        # 链路详情 (/workflows/:id)
│   ├── graph/
│   │   └── page.tsx            # 知识图谱 (/graph)
│   ├── diagnostic/
│   │   └── page.tsx            # 诊断中心 (/diagnostic)
│   ├── roadmap/
│   │   └── page.tsx            # 星链路线图 (/roadmap)
│   └── ecosystem-report/
│       └── page.tsx            # 生态报告 (/ecosystem-report)
│
├── components/
│   ├── layout/
│   │   ├── Topbar.tsx          # 顶栏
│   │   ├── Sidebar.tsx         # 侧栏导航
│   │   ├── GlobalSearch.tsx    # 全局搜索模态框
│   │   └── Breadcrumb.tsx      # 面包屑
│   ├── home/
│   │   ├── Hero.tsx            # 首页 Hero
│   │   ├── RoleTabs.tsx        # 角色切换标签
│   │   ├── DomainDock.tsx      # 六域能力卡片
│   │   ├── BizCard.tsx         # 运营诊断卡片
│   │   └── StatsRow.tsx        # 统计数据行
│   ├── catalog/
│   │   ├── SkillSearch.tsx     # 搜索 + 筛选栏
│   │   ├── SkillCard.tsx       # Skill 卡片
│   │   ├── HubCard.tsx         # Hub 编排器卡片
│   │   └── SkillDetail.tsx     # Skill 详情抽屉
│   ├── workflows/
│   │   ├── WorkflowChainCard.tsx   # 链路入口卡片
│   │   ├── WorkflowCanvas.tsx      # 流程图 (React Flow)
│   │   ├── WorkflowNode.tsx        # 自定义节点
│   │   ├── WorkflowEdge.tsx        # 自定义边
│   │   └── NodeDetailPopover.tsx   # 节点详情弹出
│   ├── graph/
│   │   ├── GraphCanvas.tsx     # 图谱画布 (D3)
│   │   ├── GraphFilter.tsx     # 图谱筛选器
│   │   └── NodeTooltip.tsx     # 节点悬浮提示
│   ├── diagnostic/
│   │   ├── ScoreRadar.tsx      # 六维雷达图
│   │   ├── IssueList.tsx       # 问题列表
│   │   └── SkillScoreTable.tsx # Skill 评分表
│   └── shared/
│       ├── Badge.tsx           # 标签组件
│       ├── Pill.tsx            # 胶囊按钮
│       ├── Skeleton.tsx        # 骨架屏
│       ├── EmptyState.tsx      # 空状态
│       └── LoadingSpinner.tsx  # 加载态
│
├── lib/
│   ├── api.ts                  # API 请求封装
│   ├── types.ts                # TypeScript 类型定义
│   ├── constants.ts            # 常量 (颜色/域名/标签)
│   └── utils.ts                # 工具函数
│
├── hooks/
│   ├── useSkills.ts            # Skill 数据 hook
│   ├── useWorkflows.ts         # 工作流数据 hook
│   ├── useGraph.ts             # 图谱数据 hook
│   └── useSearch.ts            # 搜索 hook
│
└── styles/
    ├── globals.css             # 全局样式 + CSS 变量
    └── components.css          # 组件样式 (Tailwind utilities)
```

### 9.2 技术栈

```json
{
  "framework": "Next.js 15 (App Router)",
  "language": "TypeScript (strict mode)",
  "styling": "Tailwind CSS 4 + CSS Variables",
  "state": "Zustand (全局) + React Query (服务端状态)",
  "graph": "@xyflow/react (React Flow) + dagre (布局)",
  "charts": "Recharts (雷达图/直方图)",
  "table": "@tanstack/react-table",
  "icons": "lucide-react",
  "search": "fuse.js (前端模糊搜索)",
  "validation": "zod",
  "lint": "ESLint + Prettier",
  "test": "Vitest + Testing Library"
}
```

### 9.3 后端技术栈

```json
{
  "framework": "FastAPI (Python 3.12+)",
  "data": "PyYAML + csv (读取仓库资产)",
  "orm": "SQLAlchemy 2.0 (Phase 2 持久化)",
  "database": "SQLite (MVP) → PostgreSQL (Phase 2)",
  "validation": "Pydantic v2",
  "cache": "in-memory dict (MVP) → Redis (Phase 2)",
  "test": "pytest + httpx"
}
```

---

## 10. 开发路线图

### Phase 1: 可视化与索引 (Week 1-2)

**目标**: 搭建 Next.js + FastAPI 骨架，后端读取仓库资产，前端展示首页 + Skill Catalog。

| 任务 | 优先级 | 估时 |
|------|--------|------|
| 项目脚手架 (Next.js + FastAPI) | P0 | 4h |
| 后端: SkillIndexService (CSV/YAML 解析) | P0 | 6h |
| 后端: `/api/skills` + `/api/skills/:name` | P0 | 4h |
| 后端: `/api/home/stats` + `/api/home/domains` | P0 | 2h |
| 前端: 全局框架 (Topbar + Sidebar + Layout) | P0 | 6h |
| 前端: 设计系统 (CSS 变量 + 组件基础样式) | P0 | 4h |
| 前端: 首页 (Hero + 角色Tab + 六域) | P0 | 8h |
| 前端: 星链广场 (搜索 + 筛选 + 卡片) | P0 | 8h |
| 前端: Skill 详情页 | P0 | 4h |

### Phase 2: 工作流与图谱 (Week 3-4)

| 任务 | 优先级 | 估时 |
|------|--------|------|
| 后端: `/api/workflows` + `/api/workflows/:id` | P0 | 4h |
| 后端: `/api/graph` + 路由规则解析 | P0 | 4h |
| 前端: 业务连廊 (链路卡片 + 流程图) | P0 | 12h |
| 前端: 知识图谱 (D3 力导向图) | P0 | 12h |
| 前端: 诊断中心 (雷达图 + 评分表) | P1 | 8h |
| 前端: 路线图 + 生态报告 | P1 | 8h |

### Phase 3: 任务和持久化 (Week 5-6)

| 任务 | 优先级 | 估时 |
|------|--------|------|
| 后端: Workspace/WorkflowRun/Job/Report 模型 | P1 | 6h |
| 后端: 文件上传 + 解析 | P1 | 4h |
| 前端: 工作流执行界面 | P1 | 8h |
| 前端: 报告展示页 | P1 | 6h |
| 前端: 全局搜索 (Cmd+K 模态) | P2 | 4h |
| 部署: Vercel + Docker 配置 | P1 | 4h |

### Phase 4: 智能对话 (Week 7-8)

| 任务 | 优先级 | 估时 |
|------|--------|------|
| 后端: RouteIntentService (意图匹配) | P2 | 6h |
| 后端: `/api/route-intent` | P2 | 2h |
| 前端: 链上对话界面 | P2 | 8h |
| 前端: 响应式适配 (移动端) | P2 | 6h |
| 测试: E2E + 可访问性 | P2 | 4h |

---

## 11. 附录

### 11.1 能力迁移对照表: 项目资产 → 网站模块

| 项目资产 | 路径 | → 网站模块 | 迁移方式 |
|---------|------|----------|---------|
| CSV 主表 | `layout/skills_structure.csv` | → 星链广场 Skill 列表 | GET /api/skills 读取 |
| YAML 索引 | `layout/skills_master_index.yaml` | → 图谱节点 | GET /api/graph 读取 |
| 路由规则 | `layout/routing_rules.yaml` | → 业务连廊 链路 | 解析 from/to/condition |
| 图谱边 | `layout/graph-testing/graph-edge-map-normalized.csv` | → 知识图谱 边 | 直接读取 |
| 图谱节点 | `layout/graph-testing/graph-node-map.csv` | → 知识图谱 节点 | 直接读取 |
| SKILL.md | `skills/*/SKILL.md` | → Skill 详情 | 解析 YAML frontmatter |
| 评估报告 | `docs/skill-doctor-batch-report-current.md` | → 诊断中心 | 解析表格数据 |
| 产品 PRD | `docs/product/product-prd-cross-border-growth-os-stable.md` | → 首页/连廊 文案 | 提取链路描述 |
| UIUX 规范 | `docs/product/product-uiux-cross-border-growth-os-stable.md` | → 设计系统 | 提取色彩/字体/组件 |
| 架构设计 | `docs/architecture/architecture-cross-border-growth-os-stable.md` | → 技术栈参考 | 确认技术选型 |

### 11.2 命名映射: paper2skills → 路特星链

| paper2skills | 路特星链 | 映射逻辑 |
|-------------|---------|---------|
| paper2skills Playbook | 路特星链 Lute StarLink | 品牌名更换 |
| P (brand icon) | ⭐ 或 ⟐ (星链 icon) | 视觉符号 |
| 总览 | 首页 | — |
| 场景手册 (33 playbooks) | 业务连廊 (4 workflow chains) | 静态手册 → 动态链路 |
| 智能体广场 (21 agents) | 星链广场 (81 skills) | Agent → Skill |
| 技能关系图谱 | 知识图谱 | 保留并增强 |
| 业务诊断中心 | 诊断中心 | Skill 质量诊断 |
| AI 能力路线图 | 星链路线图 | Skill 生态路线图 |
| 成熟度报告 | 生态报告 | 企业 → Skill 生态 |
| 方案库 (404) | — | 移除 |
| AI 知识库对话 | 链上对话 (Phase 2) | 意图路由对话 |
| 飞书登录 | 预留 Auth (Phase 2) | MVP 无登录 |

### 11.3 主视觉文案

**Hero 大标题**: 让每一个业务问题上链解决
**Hero 副标题**: 提效业务 · 替代业务

**能力域名称** (保持与项目一致):
- 选品决策 · Product Selection
- 上市增长 · GTM & Growth
- 运营优化 · Operations Optimization
- 供应链控制 · Supply Chain Control
- 品牌营销 · Brand Marketing
- Skill 工程 · Skill Engineering

**价值主张**:
- "81 条链，每一条都通向一个业务决策"
- "不是数据看板，不是文件目录，是让业务自动运转的决策引擎"
- "从问题到答案，只差一条链的距离"

---

**文档状态**: Draft v1.0 | **创建日期**: 2026-06-28 | **下一步**: 交叉验证可落地执行性
