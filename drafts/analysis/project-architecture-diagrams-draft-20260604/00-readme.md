---
title: 项目架构与图谱可视化交付索引
doc_type: analysis
module: project-architecture-diagrams
topic: deliverable-index
status: draft
created: 2026-06-04
updated: 2026-06-04
owner: self
source: human+ai
---

# 项目架构与图谱可视化交付索引

## 1. 交付定位

本目录用于沉淀 `lute_skills_starlink` 当前阶段的项目理解、问题域拆解、业务工作流、数据血缘和可视化图谱。

本次交付不是 UI 装饰图，而是把跨境电商业务信号、Skill 图谱、路由规则、前后端工作台、指标体系和阶段汇报闭环统一表达，服务后续产品规划、研发对齐、管理层汇报和演示材料制作。

## 2. 输出清单

| 资产 | 路径 | 用途 |
|---|---|---|
| 深度分析文档 | `project-problem-workflow-analysis-draft-20260604.md` | 项目理解、事实边界、问题域、工作流、指标和血缘解释 |
| 业务架构图 | `diagrams/business-architecture.excalidraw` / `exports/business-architecture.png` | 表达用户、业务链路、应用层、数据层和治理闭环 |
| 业务流程图 | `diagrams/business-process.excalidraw` / `exports/business-process.png` | 表达从业务信号到报告/复盘的端到端流程 |
| 数据流转图 | `diagrams/data-flow.excalidraw` / `exports/data-flow.png` | 表达数据从源文件到 API、前端和交付物的流动 |
| 指标体系图 | `diagrams/indicator-system.excalidraw` / `exports/indicator-system.png` | 表达用户价值、业务价值、商业价值、战略价值、数据价值指标树 |
| 数据血缘图 | `diagrams/data-lineage.excalidraw` / `exports/data-lineage.png` | 表达 `skills/`、`layout/`、API、UI 和报告产物的可追溯关系 |
| 专业架构 HTML | `exports/business-architecture-technical.html` | 使用 Architecture Diagram Skill 生成的非手绘技术架构视图 |
| 出图脚本 | `tools/generate-diagrams.py` | 生成 SVG、PNG、Excalidraw 和 HTML，便于重复渲染 |

## 3. Skill 使用与状态

| Skill | 状态 | 本次用途 |
|---|---|---|
| `fireworks-tech-graph` | 已按需安装并用于本轮出图，安装副产物已迁入 `tmp/outputs/fireworks-tech-graph-install-20260605/` | 生成 SVG 并导出 PNG，执行 SVG 校验和可视化预览 |
| `architecture-diagram` | 已安装 | 生成专业 HTML 技术架构图 |
| `excalidraw-diagram-generator` | 已安装 | 生成 `.excalidraw` 手绘风格源文件，并渲染 PNG 校验 |

## 4. 完整执行计划

1. 核验指定 skill 是否存在，不存在则安装并读取最小说明。
2. 用 Codegraph 读取后端 API、SkillIndex、WorkflowService、前端工作台和路由调用关系。
3. 读取正式 PRD、架构文档、阶段汇报工作流、`layout/README.md`、`skills/CBEC_SKILLS_GRAPH.md`。
4. 统计 `skills_structure.csv`、`skills_master_index.yaml`、`routing_rules.yaml`，确认 skill 数、图谱 code 数和路由规则数。
5. 执行图谱一致性校验和同步 dry-run，确认文档图谱与索引仍可用。
6. 从横向业务域拆解大类问题和小类问题。
7. 从纵向价值链拆解从数据输入到报告闭环的工作流。
8. 写入深度分析文档，并标注事实、推断、假设、未知与验证方式。
9. 生成五类手绘图：业务架构、业务流程、数据流、指标体系、数据血缘。
10. 生成专业技术架构 HTML，作为非手绘补充视图。
11. 渲染 PNG，逐张检查可打开性、布局、文字溢出和路径清晰度。
12. 执行仓库状态与目录治理自检，确认新增产物没有进入根目录业务区。

## 5. TODO 状态

| TODO | 当前状态 |
|---|---|
| Skill 核验和安装 | done |
| Codegraph 架构解析 | done |
| 正式文档与数据源读取 | done |
| 图谱一致性校验 | done |
| 横向/纵向问题域分析 | done |
| Markdown 分析文档 | done |
| Excalidraw 手绘图源文件 | done |
| SVG/PNG 导出 | done |
| Architecture HTML 输出 | done |
| 质量自检 | done |

## 6. 当前证据快照

| 项 | 当前值 | 来源 |
|---|---:|---|
| Skills 总数 | 81 | `layout/skills_structure.csv`、`layout/scripts/sync_skills.py --dry-run` |
| 跨境电商 Skills | 64 | `layout/skills_structure.csv` |
| 图谱 Codes | 60 | `layout/scripts/validate_graph_consistency.py` |
| 路由规则 | 48 | `layout/routing_rules.yaml`、校验脚本 |
| 冲突类型 | 5 | `layout/routing_rules.yaml` |
| 前端主要页面 | `/`、`/app`、`/app/workflows`、`/app/skills` | `docs/product/product-prd-cross-border-growth-os-stable.md`、`src/frontend/` |
| 后端已实现 API | `/api/health`、`/api/skills`、`/api/workflows`、`/api/routing-rules`、`/api/route-intent` | `src/backend/app/api/routes.py` |

## 7. 使用方式

优先打开 `exports/*.png` 快速查看图，使用 `diagrams/*.excalidraw` 做后续编辑，使用 `project-problem-workflow-analysis-draft-20260604.md` 作为汇报与路线图分析底稿。
