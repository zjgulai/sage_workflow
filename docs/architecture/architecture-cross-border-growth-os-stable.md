---
title: Cross-Border Growth OS 技术架构
doc_type: architecture
module: cross-border-growth-os
topic: frontend-backend-architecture
status: stable
created: 2026-06-01
updated: 2026-06-01
owner: self
source: human+ai
---

# Cross-Border Growth OS 技术架构

## 1. 架构目标

本架构目标是把 `lute_skills_starlink` 从 Skill 资产库扩展为可交互的跨境电商 AI 工作流网站，同时不破坏现有仓库治理结构。

核心原则：

- 前端负责业务体验和工作流编排，不直接解析散落文件。
- 后端统一读取仓库现有索引、图谱和路由规则。
- MVP 先做“可解释路由 + 输入收集 + 报告骨架”，再接真实执行器。
- 所有派生数据可重建，源数据仍以 `layout/` 和 `skills/` 为准。

## 2. 推荐目录结构

```text
src/
├─ frontend/
│  ├─ app/
│  ├─ components/
│  ├─ features/
│  ├─ lib/
│  └─ styles/
└─ backend/
   ├─ app/
   │  ├─ api/
   │  ├─ core/
   │  ├─ models/
   │  ├─ schemas/
   │  ├─ services/
   │  └─ main.py
   └─ tests/
```

该结构遵循仓库根目录治理原则：正式代码进入 `src/`，不在根目录新增业务脚本。

## 3. 技术选型

### 3.1 前端

| 项 | 选择 | 理由 |
|---|---|---|
| 框架 | Next.js 15 + React 19 | 支持产品页、应用页和后续部署 |
| 语言 | TypeScript strict | 降低工作流状态和 API schema 错误 |
| 样式 | Tailwind CSS + CSS variables | 支持强视觉系统和组件一致性 |
| 状态 | Zustand | 工作流构建器需要轻量全局状态 |
| 图谱 | React Flow 或自定义 SVG | 展示 Skill 节点、依赖和路由 |
| 表格 | TanStack Table | Skill Catalog 筛选和排序 |

### 3.2 后端

| 项 | 选择 | 理由 |
|---|---|---|
| 框架 | FastAPI | 轻量、类型友好、适合 API-first |
| 语言 | Python 3.12+ | 与仓库现有 Skill 脚本生态一致 |
| ORM | SQLAlchemy 2.0 | 后续持久化 workspace/job/report |
| 数据库 | PostgreSQL | 支持 JSONB 和复杂查询 |
| 校验 | Pydantic V2 | API schema 与服务层输入校验 |

## 4. 数据模型

### 4.1 派生只读模型

这些模型由仓库资产生成，不直接在数据库中人工维护。

```text
Skill
- name
- domain
- business_domain
- tech_type
- capability
- complexity
- quick_tip
- ecommerce_scenarios
- related_skills
- source_path

RouteRule
- rule_id
- from_skill
- to_skill
- condition
- threshold
- priority
- fallback
- conflict_codes
- description

WorkflowTemplate
- id
- name
- domain
- nodes
- edges
- required_inputs
- recommended_outputs
```

### 4.2 持久化业务模型

```text
Workspace
- id
- name
- created_at

WorkflowRun
- id
- workspace_id
- template_id
- goal
- status
- created_at
- updated_at

Job
- id
- workflow_run_id
- skill_name
- status
- input_payload
- output_payload
- error_message

Upload
- id
- workspace_id
- filename
- content_type
- storage_path
- parsed_schema

Report
- id
- workflow_run_id
- title
- summary
- evidence
- actions
- next_recommendations
```

## 5. API 设计

### 5.1 Skill 与路由

| Method | Path | 用途 |
|---|---|---|
| GET | `/api/skills` | 返回 Skill Catalog |
| GET | `/api/skills/{name}` | 返回 Skill 详情 |
| GET | `/api/workflows` | 返回四条主工作流模板 |
| POST | `/api/route-intent` | 根据用户目标推荐入口 Skill 和下游链路 |

### 5.2 执行与报告

| Method | Path | 用途 |
|---|---|---|
| POST | `/api/uploads` | 上传 CSV 或资料文件 |
| POST | `/api/workflow-runs` | 创建工作流运行 |
| GET | `/api/workflow-runs/{id}` | 查看运行状态 |
| POST | `/api/jobs` | 创建单个 Skill 任务 |
| GET | `/api/reports/{id}` | 查看报告 |

## 6. 服务层边界

```text
SkillIndexService
- load skills_structure.csv
- load skills_master_index.yaml
- normalize skills for API

RoutingService
- load routing_rules.yaml
- match user intent
- explain dependency path

WorkflowService
- compose workflow template
- validate required inputs
- create workflow_run and jobs

ReportService
- assemble report skeleton
- attach evidence and next recommendations

SkillRunner
- interface only in MVP
- later connects to actual skill execution
```

## 7. 前端状态流

```text
Goal Input
  -> route-intent
  -> selected workflow template
  -> missing input detection
  -> upload/context collection
  -> workflow_run creation
  -> report skeleton
```

前端不应把所有路由规则硬编码到组件中。组件只消费后端返回的节点、边和解释。

## 8. MVP 执行策略

### Phase 1：可视化与索引

- 搭建 Next.js + FastAPI 骨架。
- 后端读取 `layout/` 文件并暴露 API。
- 前端实现 Landing、Command Center、Skill Catalog。

### Phase 2：工作流编排

- 实现四条工作流模板。
- 展示节点依赖、强/软依赖、并行节点。
- 支持输入缺失检测。

### Phase 3：任务和报告

- 建立 workspace、workflow_run、job、report 模型。
- 支持 CSV 上传。
- 生成报告骨架和行动清单。

### Phase 4：SkillRunner 接入

- 定义统一执行接口。
- 先接 2-3 个低风险本地脚本型 Skill。
- 对外部 API 型 Skill 保持明确不可用提示，不伪装成功。

## 9. 质量门禁

每次实现后至少运行：

```bash
python3 layout/scripts/validate_graph_consistency.py
python3 layout/scripts/sync_skills.py --dry-run
python3 layout/scripts/sync_master_index.py --dry-run
```

前端实现后增加：

```bash
pnpm lint
pnpm test
pnpm build
```

后端实现后增加：

```bash
uv run pytest
uv run ruff check
uv run mypy src/backend
```

## 10. 插件使用计划

| 插件 | 用途 | 阶段 |
|---|---|---|
| Figma | 生成高保真 UI、组件系统、页面布局 | Phase 0-1 |
| Browser | 本地打开页面，做视觉和交互验收 | Phase 1+ |
| Vercel 或 Netlify | 前端预览部署 | Phase 2+ |
| GitHub | PR、CI、Review 流程 | Phase 2+ |

Figma 先做设计基准，Browser 再验证真实代码，不用截图替代可运行实现。
