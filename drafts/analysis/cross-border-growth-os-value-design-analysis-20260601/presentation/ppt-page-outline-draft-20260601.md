---
title: Cross-Border Growth OS PPT 页面级大纲
doc_type: analysis
module: cross-border-growth-os
topic: presentation-outline
status: draft
created: 2026-06-01
updated: 2026-06-01
owner: self
source: human+ai
---

# Cross-Border Growth OS PPT 页面级大纲

## 叙事定位

Deck profile：product-platform + strategy-leadership。

核心叙事：当前项目不是单纯 skill 仓库，也不是普通数据看板；它正在成为跨境电商团队的 AI 工作流中枢。汇报应先证明资产底座真实存在，再解释用户痛点、产品机会、功能优先级和 90 天验证路径。

视觉建议：沿用项目 UI/UX 设计规范中的全球贸易情报指挥舱风格：深海军蓝、象牙纸、航线、报关单、风险印章、skill manifest card。不要使用通用 SaaS 白底卡片模板。

## 页面大纲

| 页码 | 页面标题 | 核心论点 | 证据 / 内容 | 建议视觉 |
|---:|---|---|---|---|
| 1 | Cross-Border Growth OS | 把跨境电商 Skill 图谱变成可执行工作流 | 一句话定义、副标题、日期 | 深色航线图 + Go/Hold/No-Go 印章 |
| 2 | 当前项目已经越过“资产库”阶段 | 仓库已具备产品化底座 | 81 skills、64 CBEC skills、48 routing rules、前后端页面/API | 四层底座图：Skills / Routing / API / UI |
| 3 | 用户不是缺工具，而是缺决策链 | 关键用户在信号、分析、执行之间断裂 | 品牌负责人、选品、运营、增长、供应链任务链 | 用户任务链 swimlane |
| 4 | 四条业务闭环定义产品边界 | 产品围绕业务链路，不围绕文件目录 | 选品、上市增长、运营优化、供应链控制 | 四条航线地图 |
| 5 | 核心痛点与机会 | 最短机会是从目标路由到行动 | 信号碎片、skill 难业务化、报告不可执行、无 telemetry | 痛点 x 机会矩阵 |
| 6 | 当前实现状态 | 已完成前 3 步，但 run/report/execution 还缺 | `/`、`/app`、`/app/workflows`、`/app/skills`、API 列表 | Current vs Next capability map |
| 7 | 产品功能架构 | Experience、Application、Data、Execution 四层 | App shell、intent router、workflow composer、source metadata、SkillRunner | 分层架构图 |
| 8 | MVP 应先验证工作流闭环 | 不应先接满外部 API | MVP 范围：API 绑定、Run Workspace、Report Studio、no fake-success | MVP scope board |
| 9 | 功能优先级矩阵 | Run Workspace、API-bound Catalog、Report Studio 优先 | 评分公式和 Top 5 功能 | 优先级气泡图或排序条 |
| 10 | 数据指标体系 | 没有真实数据时，先定义采集体系 | North Star、激活、Catalog、输入质量、报告价值、治理指标 | 指标树 |
| 11 | 替代方案对比 | 差异化在“跨境语义 + skill 治理 + 可解释 workflow” | 表格：BI、研究工具、AI Chat、自动化工具、内部 skill 仓库 | 竞争雷达 / 对比表 |
| 12 | 价值解析 | 价值不仅是效率，也包括治理和数据资产 | 用户、业务、商业、战略、数据价值 | 五层价值栈 |
| 13 | 30 / 60 / 90 天路线图 | 先 pilot，再执行，再商业验证 | 30 天绑定和 run；60 天持久化和本地执行；90 天 connector 和团队化 | Timeline |
| 14 | 风险与验证计划 | 主要风险都可通过 MVP gate 控制 | 用户需求、路由信任、报告可执行、API 复杂度、数据误读 | 风险 ledger |
| 15 | 决策请求 | 批准进入 MVP pilot，而不是扩大无验证范围 | 资源请求、成功标准、下一步 checkpoint | Executive ask slide |

## 讲稿骨架

1. 先立场：这不是新增一个看板，而是把已有 skill graph 变成业务操作系统。
2. 再证据：仓库已有 81 skills、64 个跨境电商 skills、48 条路由规则，且前后端雏形已跑通。
3. 再用户：跨境电商团队的共性问题是信号分散、决策链断裂、执行动作难追踪。
4. 再产品：用四条业务链路组织产品，不按部门或文件夹组织。
5. 再路线：MVP 不追求全自动，而是先证明可解释路由、输入收集和报告行动。
6. 最后决策：给 30 天 pilot，验证目标到工作流、工作流到报告、报告到行动。

## 每页质量门槛

- 每页必须有一个明确 claim。
- 每页必须有一个 proof object：数字、流程、表格、架构图、风险 ledger 或路线图。
- 原型中的业务数值不得作为真实经营数据展示。
- 不使用“AI 自动赋能业务”这类空泛语句。
- 所有未知信息必须用“待验证”标注。
