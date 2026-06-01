---
title: Cross-Border Growth OS UI/UX 设计规范
doc_type: prd
module: cross-border-growth-os
topic: ui-ux-design-system
status: stable
created: 2026-06-01
updated: 2026-06-01
owner: self
source: human+ai
---

# Cross-Border Growth OS UI/UX 设计规范

## 1. 设计方向

视觉关键词：全球贸易情报指挥舱、商品机会雷达、航线网络、决策战情室。

不采用通用 SaaS 后台模板，不使用紫色渐变白底，不使用默认字体栈。界面必须让用户明确感受到：这是跨境电商决策系统，不是普通数据面板。

## 2. 设计原则

| 原则 | 说明 |
|---|---|
| 业务链路优先 | 页面按“目标 -> 工作流 -> 输入 -> 决策”组织，不按文件目录组织 |
| 结论优先 | 报告和卡片先展示风险、机会、动作，再展示原始信息 |
| 可解释路由 | 每个推荐 Skill 都要解释为什么出现、依赖谁、下一步去哪里 |
| 高密度但可读 | 面向运营和决策者，允许信息密度高，但层级必须清晰 |
| 未实现不伪装 | 外部 API 或执行器不可用时要明确提示，不展示假成功 |

## 3. 视觉系统

### 3.1 色彩

```text
--ink-navy: #111827
--harbor-blue: #17324D
--trade-ivory: #F4EDDC
--manifest-paper: #E5D6BA
--customs-red: #C2412D
--brass-gold: #B68A35
--signal-green: #3A8B5A
--storm-gray: #59616D
--route-cyan: #4BA3B7
```

使用方式：

- 深海军蓝作为主背景，表达全球贸易和指挥感。
- 象牙纸色作为内容卡背景，表达 manifest、报关单、贸易票据。
- 红色只用于风险、阻断、No-Go。
- 金色用于高价值机会和推荐路径。
- 青色用于航线、节点连接和工作流路径。

### 3.2 字体

建议组合：

- Display：`Fraunces` 或 `Cormorant Garamond`，用于 Hero 和关键标题。
- Data/UI：`IBM Plex Sans Condensed` 或 `Archivo`，用于高密度表格和标签。
- Mono：`JetBrains Mono`，用于 Skill code、路由规则、数据字段。

禁止默认使用 `Inter`、`Roboto`、`Arial` 或系统字体作为主要视觉语言。

### 3.3 图形语言

- 航线曲线：表达跨市场流动和工作流依赖。
- 海关印章：表达 Gate、Go/No-Go、风险裁决。
- 商品情报卡：每个 Skill 不是普通卡片，而是“可执行能力单元”。
- 雷达图层：展示价格、广告、VOC、库存、物流等风险。
- 节点链路图：展示 hard dependency、soft dependency、parallel。

## 4. 核心页面规格

### 4.1 Landing Page

目标：让用户在 15 秒内理解“这是跨境电商 AI 决策操作系统”。

模块：

- Hero：一句话定位 + 四条业务链路入口。
- Trade Route Map：用航线图展示选品、上市、运营、供应链闭环。
- Capability Dock：六域能力卡片。
- Decision Case：从 ASIN/VOC/CSV 到 Go/No-Go 的示例。
- CTA：进入 Command Center。

关键文案：

```text
Turn scattered marketplace signals into executable cross-border growth workflows.
```

### 4.2 Command Center

目标：让用户从“今天该做什么”开始，而不是从菜单开始。

模块：

- Today Signals：价格、广告、VOC、库存、物流风险摘要。
- Recommended Workflow：推荐工作流卡片。
- Skill Radar：六域能力分布。
- Recent Runs：最近运行和报告。
- Next Actions：可直接执行的动作列表。

### 4.3 Workflow Builder

目标：把 Skill Graph 变成可解释的业务链路。

模块：

- Goal Input：用户输入目标。
- Route Explanation：系统解释推荐链路。
- Node Canvas：节点图，区分 hard、soft、parallel。
- Missing Inputs：缺失数据提示。
- Launch Run：创建工作流运行。

节点样式：

- 数据洞察：圆角数据芯片。
- 产品企划：带裁决印章的卡片。
- 销售运营：高对比 KPI 卡。
- 品牌营销：内容资产卡。
- 供应链：时间轴/库存条。
- GTM：路线图卡。

### 4.4 Skill Catalog

目标：让用户快速找到可用能力，并理解输入输出。

模块：

- Search：按关键词、业务域、技术类型、复杂度。
- Skill Card：能力、quick_tip、关联 Skill、复杂度。
- Detail Drawer：输入、输出、依赖、路由规则。
- Add to Workflow：加入当前链路。

### 4.5 Run Workspace

目标：把“我要分析”转成结构化任务。

模块：

- Objective Panel：目标、市场、平台、时间范围。
- Input Dock：CSV 上传、ASIN 列表、URL、文本上下文。
- Validation Panel：必填字段、格式、缺失项。
- Job Queue：即将运行的 Skill 任务。

### 4.6 Report Studio

目标：输出可执行结论，而不是长报告堆叠。

模块：

- Executive Verdict：Go / Hold / No-Go。
- Opportunity Board：机会点。
- Risk Ledger：风险账本。
- Evidence Stack：证据来源。
- Action Queue：行动项。
- Next Workflow：下游推荐。

## 5. 组件清单

| 组件 | 用途 |
|---|---|
| `TradeRouteHero` | 首页主视觉 |
| `DomainDock` | 六域能力入口 |
| `WorkflowNode` | Skill 节点 |
| `RouteEdge` | 依赖连线 |
| `RiskLedgerCard` | 风险账本 |
| `OpportunityStamp` | 机会/Go 标记 |
| `SkillManifestCard` | Skill Catalog 卡片 |
| `InputCargoDock` | 上传和输入区域 |
| `ReportVerdictPanel` | 报告结论区 |
| `ActionQueue` | 下一步行动 |

## 6. 动效

- 首页加载：航线从左下向右上绘制，随后业务域卡片错峰进入。
- Workflow Builder：节点按依赖顺序展开，hard dependency 连线更粗。
- Skill Card hover：像货运标签一样轻微抬起，显示来源路径。
- Report Studio：Verdict 印章落下，不使用夸张弹跳。

## 7. Figma 首轮交付范围

首轮 Figma 不做所有页面，只做能决定视觉方向的三屏：

1. Landing Hero + Capability Dock
2. Command Center
3. Workflow Builder

首轮组件：

- 色彩变量
- 字体规范
- Skill Manifest Card
- Workflow Node
- Risk Ledger Card
- Primary CTA

## 8. 可访问性约束

- 正文与背景对比度不低于 WCAG AA。
- 风险状态不能只靠颜色表达，必须带文本标签或图标。
- 节点图必须有列表视图替代。
- 所有上传控件必须支持键盘操作。

## 9. 设计验收标准

- 用户能在首页 15 秒内理解产品用途。
- Command Center 不出现通用 BI 模板感。
- Workflow Builder 能清楚解释为什么推荐某条链路。
- Skill Catalog 不只是目录，而像可执行能力市场。
- 报告页先给动作，再给证据。
