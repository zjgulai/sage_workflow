---
title: Lute Starlink 前端工作台
doc_type: other
module: cross-border-growth-os
topic: frontend-runtime
status: stable
created: 2026-06-01
updated: 2026-06-03
owner: self
source: human+ai
---

# Lute Starlink 前端工作台

Next.js 15 + React 19 前端，用于展示跨境电商 Skill 知识图谱、工作流路由、Skill 资产库和阶段性汇报入口。

## Commands

```bash
pnpm install
pnpm typecheck
pnpm build
pnpm test:e2e
pnpm dev
```

首页可以在没有后端时完成基础展示。应用页依赖 FastAPI 后端，运行时通过 `NEXT_PUBLIC_API_BASE_URL` 指向 API，默认 `http://localhost:8000`。
`pnpm test:e2e` 会通过 Playwright 同时启动 `../backend` 的 FastAPI 服务和当前 Next.js 前端，覆盖首页交互、工作流推荐、Skill 搜索和移动端横向溢出检查。

## Routes

- `/`: 交互式中文项目总览页，把业务信号转成推荐工作流、图谱路径、证据缺口和下一步动作。
- `/app`: 跨境增长驾驶舱，展示业务信号、推荐工作流、风险账本和图谱健康度。
- `/app/workflows`: 工作流编排页，读取 `/api/workflows`、`/api/routing-rules` 和 `/api/route-intent`。
- `/app/skills`: Skill 资产库，读取 `/api/skills?limit=250`，避免默认分页只返回前 48 个节点导致工作流节点不可检索。

设计语言采用中文专业控制台风格：墨黑、宣纸米、朱砂、铜金和青绿信号线，重点表达工作流链路、图谱节点、路由规则和入库闭环。
