---
title: Cross-Border Growth OS Backend
doc_type: other
module: cross-border-growth-os
topic: backend-runtime
status: stable
created: 2026-06-01
updated: 2026-08-21
owner: self
source: human+ai
---

# Cross-Border Growth OS Backend

FastAPI backend for exposing the repository skill catalog, workflow templates, and deterministic intent routing.

## Commands

```bash
uv sync
uv run pytest
uv run uvicorn app.main:app --reload --port 8000
```

The backend reads the repository root from `LUTE_SKILLS_ROOT` when set. Otherwise it resolves the root from the current source tree and reads:

- `layout/skills_structure.csv`
- `layout/routing_rules.yaml`
- `layout/discovery_contexts.yaml`
- `layout/skill_runtime_registry.yaml`（仅校验 discovery Candidate；当前不构成执行授权）

MVP scope is read-only indexing and route explanation. It does not execute external marketplace APIs or run arbitrary skills.

## API

- `GET /api/health`: service and repository source paths.
- `GET /api/skills`: searchable skill catalog from `layout/skills_structure.csv`.
- `GET /api/skills/{name}`: skill detail by canonical directory name.
- `GET /api/workflows`: four cross-border ecommerce workflow templates.
- `GET /api/routing-rules`: normalized route rules from `layout/routing_rules.yaml`.
- `GET /api/chat/route-intent`: deterministic context-first intent routing. Query params: `query`, `use_llm`, `workflow_context=general|voc-comment-analysis`.

`general` 对没有显式任务动作的裸内容 fail-closed，返回澄清问题；显式选择 `voc-comment-analysis` 后，裸内容默认路由到 `voc-single-post-intelligence-mining`。返回的 `runtime_stage=candidate` 不代表 Skill 已获执行权限。
