---
title: Cross-Border Growth OS 深度功能设计与价值解析
doc_type: analysis
module: cross-border-growth-os
topic: value-design-analysis
status: draft
created: 2026-06-01
updated: 2026-06-01
owner: self
source: human+ai
---

# Cross-Border Growth OS 深度功能设计与价值解析

## 0. 分析边界

本分析基于当前仓库内容，不引入外部官网、竞品资料或用户访谈。可验证来源包括 `README.md`、`docs/product/`、`docs/architecture/`、`layout/skills_structure.csv`、`layout/routing_rules.yaml`、`src/frontend/`、`src/backend/` 和测试文件。

关键限制：

- 当前没有真实用户行为数据、生产日志、收入数据、GMV、广告消耗、库存、转化率或客户反馈。
- 当前前端中展示的 `+8.4%`、`$12.7k`、`21d` 等数值是原型文案，不得当作真实业务洞察。
- 竞品部分只做“替代方案类别”分析，不声称外部产品当前功能状态。

反面论点：如果目标只是维护 AI Agent Skills 仓库，那么建设 Web 产品层会增加维护成本。但从当前 PRD、架构和前端代码看，项目已经明确转向“把 skill graph 产品化为跨境电商工作流中枢”，因此下一阶段应验证业务工作流闭环，而不是继续只扩充 skill 数量。

## 1. 项目一句话定义

Cross-Border Growth OS 是一个把跨境电商 AI Skill 资产、路由规则和业务图谱转化为可解释工作流的决策操作系统，帮助品牌团队从市场信号进入选品、上市、运营和供应链行动闭环。

## 2. 事实 / 推断 / 假设 / 未知信息表

| 类型 | 内容 | 依据 | 可信度 | 验证方式 |
|---|---|---|---|---|
| 事实 | 当前仓库是 AI Agent Skill 工程化仓库，包含正式 skills、孵化区、结构化索引和治理流程。 | `README.md` | 高 | 读取仓库文档和目录 |
| 事实 | 当前 `layout/skills_structure.csv` 有 81 个 skills，其中 64 个标记为跨境电商。 | CSV 解析 | 高 | 运行 CSV 统计 |
| 事实 | 当前 `layout/routing_rules.yaml` 有 48 条路由规则：20 条 CBEC、20 条 Ecommerce、8 条知识工程。 | YAML 解析 | 高 | 运行 YAML 统计 |
| 事实 | 当前前端已实现 `/`、`/app`、`/app/workflows`、`/app/skills`。 | `src/frontend/app` | 高 | Next build 和 HTTP smoke |
| 事实 | 当前后端已暴露 `/api/skills`、`/api/workflows`、`/api/routing-rules`、`/api/route-intent`。 | `src/backend/app/api/routes.py` | 高 | API 测试 |
| 推断 | 项目最短价值路径是先验证“从业务目标到推荐工作流再到报告动作”的闭环，而不是先接完整外部平台 API。 | PRD 暂不包含外部平台完整 API；架构定义 SkillRunner 后置 | 高 | 做无外部 API 的 pilot usability test |
| 推断 | 用户真正要买的不是 skill 列表，而是决策速度、行动质量和可追溯证据。 | PRD 目标用户痛点、UIUX 结论优先原则 | 中 | 用户访谈和任务完成测试 |
| 假设 | 品牌团队愿意用一个统一工作流入口替代多个孤立工具的手动拼接。 | 用户痛点来自 PRD，而非访谈 | 中 | 5-8 个目标用户访谈；原型测试 |
| 假设 | 工作流完成质量比注册量更适合作为 MVP 北极星指标。 | PRD 成功指标 | 中 | Pilot 中对比使用频率、动作完成率和复用率 |
| 未知 | 实际用户角色优先级、预算归属、采购触发点。 | 未提供用户访谈或销售资料 | 高 | 访谈品牌负责人、运营负责人和选品经理 |
| 未知 | 真实数据接入优先级：Amazon Ads、Seller Central、Keepa、CSV、ERP 或物流。 | 暂无客户数据源 | 高 | 统计用户现有数据导出和 API 权限 |
| 未知 | 功能是否能带来可量化 ROI。 | 无生产数据 | 高 | 建立 pilot 指标和前后对照 |

完整资料索引见 `tables/source-index.csv`。

## 3. 目标用户与用户任务链

### 3.1 核心用户

| 用户 | 关键任务 | 当前痛点 | 产品应交付的结果 |
|---|---|---|---|
| 品牌负责人 | 判断新品方向和资源投入 | 信息分散，决策链不透明 | Go / Hold / No-Go 裁决、证据、下一步动作 |
| 选品经理 | 发现和验证 SKU 机会 | 数据多但动作不明确 | 机会矩阵、JTBD 验证、缺失输入提示 |
| Amazon 运营 | 优化 Listing、PPC、价格、评价 | 分析和执行割裂 | Listing 修复、PPC 动作、价格和竞品风险 |
| 增长营销 | 设计上市策略、ICP、内容、外联 | 内容资产和定位不连贯 | GTM 路线图、ICP 卡片、品牌语调、内容套件 |
| 供应链负责人 | 控制库存、供应商、物流风险 | 需求预测和供应约束未闭环 | 补货点、安全库存、供应商风险和异常队列 |
| Skill 维护者 | 保持 skill 资产可复用、可验证 | UI 产品层可能与仓库源数据漂移 | 以 `layout/` 和 `skills/` 为唯一源数据 |

### 3.2 用户任务链

```text
业务目标输入
  -> 推荐工作流
  -> 展示 skill 节点与依赖
  -> 收集必需输入
  -> 创建 run 和 job 草稿
  -> 生成报告骨架
  -> 输出行动清单
  -> 推荐下游工作流
```

当前实现覆盖前 3 步的雏形：页面、工作流预览、技能目录和路由 API 已存在。尚未覆盖 run 持久化、上传、报告和真实执行。

## 4. 核心痛点与机会清单

| 痛点 | 机会 | 依据 | 可信度 | 验证方式 |
|---|---|---|---|---|
| 跨境电商信号碎片化 | Command Center 从风险和机会信号切入，而不是从菜单切入 | PRD、UIUX | 中 | 用户能否在 60 秒内进入正确工作流 |
| Skill 资产业务可用性低 | Skill Catalog 从目录变成“能力市场”，展示输入、输出、依赖和加入工作流 | 81 个 skills 和 PRD | 高 | 搜索成功率、add-to-workflow rate |
| 路由不透明会降低信任 | Workflow Builder 展示节点、依赖、规则和缺失输入 | 48 条路由规则 | 高 | 解释有用性评分、推荐纠错率 |
| 报告容易变成长文档 | Report Studio 强制先给 verdict、risk ledger、action queue | UIUX 结论优先 | 中 | 行动项完成率和报告复用率 |
| 外部 API 未接入时易伪装成功 | 所有不可用执行器必须显示 unavailable，不返回假成功 | 架构 MVP 范围 | 高 | no fake-success 自动化测试 |
| 无真实数据无法证明 ROI | 先建立事件、来源、质量和动作指标体系 | 当前缺 telemetry | 高 | pilot 前埋点和数据质量检查 |

详细清单见 `tables/problem-opportunity-list.csv`。

## 5. 数据指标体系或数据洞察

### 5.1 已有数据洞察

这些是仓库资产数据，不是业务运营数据：

- Skills 总数：81。
- 跨境电商 Skills：64。
- 路由规则：48，其中 CBEC 20、Ecommerce 20、知识工程 8。
- 复杂度分布：`standard` 40、`complex` 37、`minimal` 4。
- 跨境电商 skills 中 `standard` 38、`complex` 22、`minimal` 4。

可支持的结论：仓库已有足够的结构化 skill 和路由基础，具备产品化为工作流入口的条件。

不可支持的结论：不能证明用户愿意使用、不能证明节省多少时间、不能证明业务 ROI。

### 5.2 应采集指标体系

| 层级 | 指标 | 用途 |
|---|---|---|
| 北极星 | Qualified workflow run completed | 验证 skill graph 是否转化为业务工作流 |
| 激活 | Goal to recommended route time | 验证是否达到 60 秒内推荐路径 |
| Catalog | Skill search success rate | 验证能力目录是否可用 |
| 输入质量 | Missing input detection accuracy | 验证工作流能否避免低质量报告 |
| 报告价值 | Action item completion rate | 验证输出是否能驱动行动 |
| 业务效果 | Decision cycle time | 验证决策速度是否改善 |
| 数据治理 | Source freshness coverage | 避免过期、不明来源数据进入分析 |
| 信任 | No fake-success rate | 确保不可用执行器不会伪装成功 |

完整指标表见 `tables/data-metrics-framework.csv`。

## 6. 竞品与替代方案分析

本节不使用外部实时竞品资料，只分析用户当前可能采用的替代方案类别。

| 替代方案 | 优势 | 相对机会 |
|---|---|---|
| 手工表格 + 分析师笔记 | 灵活、低成本 | 缺少可复用路由、证据追踪和团队一致性 |
| Marketplace 原生后台 | 接近数据源 | 平台割裂，不能覆盖跨工作流决策 |
| 通用 BI 看板 | 擅长历史指标展示 | 通常是被动监控，不能直接生成 skill 路由和行动 |
| 电商研究工具 | 研究深度强 | 容易产生更多信号，但不一定变成内部执行流程 |
| AI Chat + Prompt 库 | 灵活、上手快 | 输入输出不稳定，难审计、难复用、难治理 |
| 工作流自动化工具 | 自动化能力强 | 需要自行构建跨境电商语义和 skill 元数据 |
| 当前 skill 仓库本身 | 资产治理强 | 缺少业务 UI、路由解释、报告和执行层 |

核心差异化应是：跨境电商语义 + Skill 源数据治理 + 可解释工作流 + 行动导向报告。

## 7. 产品功能架构

### 7.1 当前已有

| 层 | 当前能力 |
|---|---|
| 前端 | Landing、Command Center、Workflow Builder、Skill Catalog |
| 后端 | Skills API、Workflow API、Routing Rules API、Route Intent API |
| 数据源 | `skills_structure.csv`、`routing_rules.yaml`、图谱文档 |
| 治理 | 图谱一致性校验、索引 dry-run、测试覆盖部分 API |

### 7.2 应补齐的产品架构

```text
Experience Layer
  Landing
  Command Center
  Workflow Builder
  Skill Catalog
  Run Workspace
  Report Studio

Application Layer
  Intent Router
  Workflow Composer
  Input Validator
  Run/Job Manager
  Report Assembler
  Action Queue

Data/Governance Layer
  Skills Index
  Routing Rules
  Source Metadata
  Event Telemetry
  Validation Scripts

Execution Layer
  SkillRunner Interface
  Local low-risk skills
  External connector adapters
  Unavailable-state guardrails
```

### 7.3 功能到用户、痛点、价值、指标映射

| 功能 | 用户 | 场景 | 痛点 | 价值 | 指标 |
|---|---|---|---|---|---|
| API 绑定 Skill Catalog | 选品经理、维护者 | 从业务问题找 skill | 目录难用、元数据漂移 | 找到可用能力并保持源数据一致 | Search success、drift incidents |
| Route Explanation Graph | 品牌负责人、选品经理 | 判断推荐路径是否可信 | 黑盒推荐 | 提升信任和可纠错性 | Explanation rating、route correction |
| Run Workspace | 运营、选品经理 | 填目标、上传数据、生成 run | 输入散乱 | 把分析请求结构化 | Workflow creation、input validation |
| Report Studio | 品牌负责人、运营 | 查看结论和行动 | 报告不可执行 | 输出 verdict、风险、行动 | Action completion |
| SkillRunner Guarded Execution | 研发、维护者 | 执行低风险本地 skill | 自动化不可控 | 小范围可执行闭环 | No fake-success、successful guarded runs |

## 8. 功能优先级矩阵

评分公式：

```text
功能优先级 = 用户痛点强度 × 使用频率 × 用户价值 × 商业价值 × 可验证性 ÷ 实现复杂度
```

Top 5：

| 排名 | 功能 | 分数 | 判断 |
|---|---:|---:|---|
| 1 | Run Workspace with input validation | 833.3 | 最短闭环，不做它无法证明工作流价值 |
| 2 | Live API-bound Skill Catalog | 800.0 | 已有 API，低复杂度，直接降低 UI/数据漂移 |
| 3 | Report Studio with action queue | 666.7 | 报告是业务价值承接点 |
| 4 | Route Explanation Graph | 533.3 | 决定用户是否信任推荐 |
| 5 | API-backed workflow builder | 426.7 | 当前前端本地数据需要切到后端契约 |

完整矩阵见 `tables/feature-priority-matrix.csv`。这些评分是基于当前文档和代码的产品假设，不是用户调研结果。

## 9. MVP / V1 / V2 路线图

### MVP：0-30 天

目标：证明 skill graph 能驱动可信工作流体验。

范围：

- 前端 `/app/skills` 绑定真实 `/api/skills`。
- `/app/workflows` 绑定 `/api/workflows`、`/api/routing-rules`、`/api/route-intent`。
- 实现 `/app/run`：目标输入、CSV/ASIN/VOC 输入、缺失项提示。
- 实现报告骨架：verdict、risk ledger、evidence stack、action queue。
- 加入事件埋点和 no fake-success 状态。

退出标准：

- 四条主工作流从目标到报告骨架都能演示。
- 用户从目标到推荐链路小于 60 秒。
- 缺失输入提示准确率达到可用阈值。

### V1：31-60 天

目标：让工作流可复用、可追踪、可执行少量本地 skill。

范围：

- workspace、workflow_run、job、report 持久化。
- action queue 状态流转。
- 接入 2-3 个低风险本地 SkillRunner。
- 报告导出和下游工作流推荐。
- 初版管理视图：运行状态、失败原因、数据来源。

### V2：61-90 天

目标：验证商业化和外部数据扩展。

范围：

- 接入优先级最高的外部数据源或 CSV 标准模板。
- 团队 workspace 和权限。
- 运营指标面板和数据质量看板。
- Governance/Admin Console。
- Pilot ROI 评估。

路线图表见 `tables/roadmap.csv`。

## 10. 价值解析

### 用户价值

用户不需要记住哪个 skill 解决哪个问题；只要输入业务目标，系统给出推荐工作流、必需输入、证据和动作。

衡量方式：目标到推荐链路时间、工作流完成率、缺失输入纠正次数、用户对推荐解释的评分。

### 业务价值

从“看数据”推进到“做决策和执行动作”。尤其适合选品、GTM、运营优化和供应链这类跨部门链路。

衡量方式：决策周期、报告行动项完成率、重复工作流使用率。

### 商业价值

如果 pilot 证明团队反复使用并能缩短决策周期，产品可以从内部工具演进为工作流订阅、团队协作或数据连接服务。

衡量方式：pilot 留存、每团队月活工作流、付费意愿、扩展连接器需求。

### 战略价值

保留 `layout/` 与 `skills/` 作为源数据，避免业务产品层脱离 skill 治理。这是相对通用 AI Chat 或普通 BI 的关键壁垒。

衡量方式：索引漂移事件、图谱验证通过率、API 和前端数据一致性。

### 数据价值

一旦工作流、输入、报告和动作被结构化记录，系统可以积累跨境电商任务数据集：目标、输入质量、推荐路径、报告动作和业务结果。

衡量方式：事件覆盖率、来源新鲜度、动作闭环率、报告证据复用率。

## 11. 主要风险与验证计划

| 风险 | 影响 | 验证计划 |
|---|---|---|
| 用户并不需要统一工作流，只想要单点工具 | 产品复杂度浪费 | 访谈和任务测试：是否愿意从业务目标进入，而不是从工具菜单进入 |
| 路由推荐不可信 | 用户回到手工流程 | 在 Workflow Builder 中暴露规则、依赖、缺失输入和用户纠错 |
| 报告不可执行 | 产品停留在“生成文档” | 每条报告结论必须绑定 action、owner、source、next workflow |
| 外部 API 复杂度拖垮 MVP | 延迟验证核心价值 | MVP 先支持 CSV/手动输入和只读 skill/routing；外部连接器后置 |
| UI 原型指标被误认为真实业务数据 | 管理层误判 | 所有原型数值标注 demo/mock；上线前接 telemetry |
| 前端本地预览数据和后端源数据漂移 | 信任受损 | 前端绑定 API；增加 contract tests 和 smoke tests |

## 12. 30 / 60 / 90 天行动计划

### 30 天

- 绑定前端 Skill Catalog 和 Workflow Builder 到真实 API。
- 实现 `/app/run` 输入工作台。
- 定义 workflow_run、job、report 的最小数据模型。
- 建立事件埋点：goal_input、route_recommended、input_validated、run_created、report_generated、action_completed。
- 完成 5 个目标用户可用性测试。

### 60 天

- 加入持久化、报告骨架、行动队列。
- 接入 2-3 个低风险本地 skill 执行路径。
- 建立 no fake-success 自动化测试。
- 做 2 个跨境电商场景 pilot：选品决策链、运营优化链。
- 根据 pilot 结果调整优先级矩阵。

### 90 天

- 选择一个外部数据连接方向做受控接入。
- 加入团队 workspace 和权限。
- 上线数据质量与治理状态看板。
- 形成管理层汇报：使用、完成率、动作闭环、周期缩短、风险。
- 决策是否进入商业化或内部平台化阶段。

## 13. PPT 页面级大纲

1. 封面：Cross-Border Growth OS - 从 Skill 仓库到跨境电商工作流中枢。
2. 一句话定义和当前阶段：已有 skill graph，正在产品化。
3. 事实底座：81 skills、64 CBEC skills、48 routing rules、当前前后端能力。
4. 用户和任务链：品牌负责人、选品、运营、增长、供应链、Skill 维护者。
5. 核心问题：信号碎片化、skill 难业务化、报告不可执行。
6. 产品机会：目标 -> 路由 -> 输入 -> 报告 -> 行动。
7. 当前产品架构：前端、后端、数据源、治理。
8. 功能架构蓝图：Experience / Application / Data / Execution。
9. 功能优先级矩阵：Run Workspace、API-bound Catalog、Report Studio。
10. 数据指标体系：不编造数据，先定义采集和验证。
11. 替代方案对比：BI、研究工具、AI Chat、自动化工具、skill 仓库。
12. 价值解析：用户、业务、商业、战略、数据价值。
13. 30/60/90 天路线图。
14. 风险和验证计划。
15. 管理层决策请求：是否批准进入 MVP pilot。

完整 PPT 叙事见 `presentation/ppt-page-outline-draft-20260601.md`。

## 14. 60-90 秒视频脚本

视频主线：跨境电商团队不是缺工具，而是缺一条从信号到行动的可信路径。Cross-Border Growth OS 把已有 skill graph 转成业务工作流。

完整脚本见 `video/product-value-video-script-60-90s-draft-20260601.md`。

## 15. 质量自检

| 检查项 | 结果 | 说明 |
|---|---|---|
| 是否区分事实与假设？ | 通过 | 第 2 节明确事实、推断、假设、未知 |
| 是否避免编造数据？ | 通过 | 只使用仓库资产统计；业务数据均标注缺失 |
| 功能是否对应真实痛点？ | 部分通过 | 功能对应 PRD 痛点，但真实用户访谈仍缺失 |
| 价值是否可量化？ | 部分通过 | 已给指标体系，但尚无生产数据 |
| 是否给出验证计划？ | 通过 | 第 11、12 节给出验证和行动计划 |
| PPT 和视频是否忠于前面分析？ | 通过 | 两者均围绕同一事实、价值和路线图 |
