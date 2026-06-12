---
title: Cross-Border Growth OS 产品状态
doc_type: prd
module: cross-border-growth-os
topic: product-status
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# Cross-Border Growth OS 产品状态

## 1. 当前定位

Cross-Border Growth OS 当前是建立在 `lute_skills_starlink` Skill 资产库上的只读工作流路由与展示 MVP。

它已经能把 `layout/`、`skills/` 和路由规则转成可浏览、可解释的产品界面；它还不是完整的执行型工作流系统。

## 2. 已实现范围

| 路由 | 状态 | 当前能力 |
|---|---|---|
| `/` | done | 中文交互总览页；按业务信号展示推荐工作流、图谱路径、证据缺口和下一步动作 |
| `/app` | done | 驾驶舱；展示推荐工作流、风险账本、图谱健康度和近期执行样例 |
| `/app/workflows` | done | 工作流编排页；读取 FastAPI `/api/workflows`、`/api/routing-rules`、`/api/route-intent` |
| `/app/skills` | done | Skill 资产库；读取 `/api/skills?limit=250`，支持搜索、业务域筛选和节点详情 |
| `src/backend` | done | FastAPI 只读 API；读取 `layout/skills_structure.csv` 和 `layout/routing_rules.yaml` |
| `layout` 校验 | done | 81 个 Skill、60 个 graph code、48 条路由规则通过一致性校验 |

## 3. 部分实现范围

| 能力 | 状态 | 当前边界 |
|---|---|---|
| 工作流推荐 | partial | 通过关键词匹配选择 4 条主链路；尚未做真正图谱推理、歧义处理或多意图拆分 |
| 缺失输入提示 | partial | 前端展示 required inputs 和 API next steps；尚未绑定真实上传、字段校验或任务创建 |
| 图谱健康度 | partial | UI 展示 81/60/48 和 0 错误；数据仍有硬编码成分，尚未完全来自 API |
| 报告闭环 | partial | 首页和驾驶舱展示报告/行动样例；尚未生成真实 Report Studio 产物 |

## 4. 未实现范围

| 路由或能力 | 状态 | 说明 |
|---|---|---|
| `/app/run` | planned | 执行工作台尚未实现 |
| `/app/reports/:id` | planned | 报告中心尚未实现 |
| CSV / 文件上传 | planned | 后端没有 upload endpoint 或文件解析流程 |
| `workflow_run` | planned | 没有运行记录模型 |
| `job` | planned | 没有 Skill 任务模型 |
| `report` | planned | 没有报告模型和报告生成服务 |
| `SkillRunner` | planned | 真实 Skill 执行接口尚未接入 |
| PostgreSQL / SQLAlchemy | planned | 架构文档中保留为后续持久化方案 |
| 多租户、权限、计费 | out_of_scope | 不属于当前 MVP |
| 外部平台 API 自动执行 | out_of_scope | 当前不伪装 Amazon、Keepa、Reddit、YouTube、eBay 等外部执行成功 |

## 5. 当前质量基线

最近一次本地质量门禁结果：

| 门禁 | 结果 |
|---|---|
| backend pytest | 8 passed |
| layout pytest | 7 passed |
| Skill Python 回归测试 | 76 passed |
| graph consistency | passed |
| sync skills dry-run | total=81，TODO=0 |
| sync master index dry-run | skills=81，graph_code_entries=60 |
| frontend typecheck | passed |
| frontend build | passed |
| frontend e2e | 9 passed，1 skipped |

## 6. 下一阶段进入条件

先完成以下治理任务，再推进 `/app/run` 和 Report Studio：

- CI 覆盖当前质量门禁。
- 工作流模板和图谱健康数字收敛到单一事实源。
- `route_intent` 增加低置信度、无匹配和歧义场景处理。
- `under_review_skill/lute-skills-security-validator/` 补齐真实审计样例和 tests。
