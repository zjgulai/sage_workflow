---
title: Cross-Border Growth OS Backend
doc_type: other
module: cross-border-growth-os
topic: backend-runtime
status: stable
created: 2026-06-01
updated: 2026-06-01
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

MVP scope is read-only indexing and route explanation. It does not execute external marketplace APIs or run arbitrary skills.
