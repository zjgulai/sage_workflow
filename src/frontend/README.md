---
title: Cross-Border Growth OS Frontend
doc_type: other
module: cross-border-growth-os
topic: frontend-runtime
status: stable
created: 2026-06-01
updated: 2026-06-01
owner: self
source: human+ai
---

# Cross-Border Growth OS Frontend

Next.js 15 + React 19 frontend for the cross-border ecommerce workflow website.

## Commands

```bash
pnpm install
pnpm typecheck
pnpm build
pnpm dev
```

The frontend can run without the backend for the landing experience. Runtime API helpers use `NEXT_PUBLIC_API_BASE_URL`, defaulting to `http://localhost:8000`.

## Routes

- `/`: product landing page.
- `/app`: command center for signals, recommended workflow, recent runs, and risk ledger.
- `/app/workflows`: interactive workflow builder with deterministic intent preview.
- `/app/skills`: searchable skill catalog preview.

The `/app` routes use local build-safe data from `lib/workflow-data.ts` for the MVP interface. API helpers in `lib/api.ts` mirror the backend contracts for later live data binding.
