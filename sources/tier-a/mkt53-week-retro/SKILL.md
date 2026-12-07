---
name: mkt53-week-retro
description: Run a closing weekly retrospective for the mkt53 market-insight dashboard — verifies the data-plane gate, inventories unfinished DQ waves against EXECUTION_TODO, and writes a dated retro file so the loop actually closes. Use when the user asks to 回顾/复盘本周会话任务, 盘点未完成, or 给出下一批执行方案 for mkt53.
---

# mkt53 Weekly Retro

## Why this skill exists

The same retro request was issued 5+ times (nmem threads dated 2026-11-01) and never produced a
closing artifact. Each run re-derived facts, found nothing new, and ended mid-analysis. This skill
makes the output a file, not a chat message.

## Hard rules

1. **Never trust `git diff` as "this week".** Working-tree changes carry the *last commit's* date, not
   their own. Always cross-check with `stat -f '%Sm'`. In 2026-11 the mkt53 worktree had 79 modified
   files whose mtimes were 2026-07-29/30 and 2026-08-09 — three months of uncommitted governance work
   that `git diff` alone presents as current.
2. **`node_modules` may be absent.** Every data gate imports `typescript`, so with no install all
   audits fail with `ERR_MODULE_NOT_FOUND` and look like code breakage. Run `npm ci` in `app/` first,
   then re-run gates. Never report a gate failure before confirming install state.
3. **Never promote dry-run to capability.** `ready-for-authorized-implementation`,
   `ready-for-authorized-connector-implementation`, and `ready-for-readiness-gate` all mean
   *preconditions satisfied*, not *capability present*. An Amazon source stays
   `blocked-owner-evidence-required` until an owner submission plus an authorized snapshot exist.
4. **Production is login-gated.** `https://mkt.lute-tlz-dddd.top` returns 302 to unauthenticated
   clients (P0-05 gate, active 2026-07-24). A 302 is expected, not an outage. Do not claim production
   is broken from an unauthenticated probe.

## Procedure

### 1. Establish the real time window

```bash
cd /Users/pray/project/mkt53
git log --since="<week-start>" --pretty=format:'%h|%ad|%s' --date=short
git diff --name-only HEAD | while read -r f; do [ -f "$f" ] && stat -f '%Sm' -t '%Y-%m-%d' "$f"; done | sort | uniq -c
```

If mtimes cluster outside the requested week, say so explicitly and treat the older work as
**uncommitted backlog**, not this week's output.

### 2. Verify the gates (install first)

```bash
cd app
npm ci --prefer-offline --no-audit --no-fund
npm run test                        # 266/266 as of 2026-11-02
npm run lint
npm run data:audit:json             # issues must be 0
npm run data:audit:plane            # NEW — dual-write, schedule, evidence-timestamp gate
npm run data:route-readiness:check
npm run data:freshness:check
```

`data:audit:plane` is the gate that did not exist before 2026-11-02. It catches what
`data:audit:deep --strict` misses: periodic/weekly byte drift, an overdue `nextScheduledAt`, and
`planned` records carrying a `capturedAt`. It currently exits 1 with 40 issues — that is real signal,
not a broken script.

### 3. Read the authoritative backlog

`docs/reviews/mkt53-data-completeness-mece-20260729/EXECUTION_TODO.md` is the single source of truth.
Do not invent status. Current shape:

- **Closed**: DQ-010 – DQ-017, DQ-040 (local contract coverage only).
- **Blocked on business owner**: DQ-020 Amazon (0/67 mapping, no owner submission, no snapshot).
- **Not started**: DQ-021 CRM, DQ-022 Social, DQ-023 VOC/NLP, DQ-024 ERP, DQ-025 Customs, DQ-026 Interviews.
- **Not started**: DQ-030 – DQ-034 backend/AI productization.
- **Release gate**: DQ-041 – DQ-045 open.

Map any finding back to a DQ id. A finding with no DQ id either becomes a new DQ or gets dropped.

### 4. Write the artifact

Write `docs/reviews/mkt53-week-retro-<YYYYMMDD>.md` with frontmatter per AGENTS.md §12, containing:
pitfalls (with file evidence), reusable assets created, unfinished inventory with blockers, and the
next batch plan. **The retro is not done until this file exists.**

### 5. Close the loop in memory

```bash
nmem m add "<one-paragraph retro结论>" -t "mkt53 周报复盘 <YYYYMMDD>" -i 0.8
```

Without this step the next session re-derives everything — which is exactly what happened 5 times.

## Known traps in this repo

- `periodic-data/` is canonical; `weekly-data/` is a legacy compat path. Only the recovery-candidate
  script historically checked they match. `data:audit:plane` now checks it continuously.
- `latest.json` `sources[].status = 'ok'` means **URL reachable only** — not `verified`, not
  `canDisplayAsFact`. Do not let these three words collapse into each other.
- `public-evidence-samples.json` `mode` is `dry-run` with `networkCalls=0`. Treat all 39 records as
  planned, regardless of their `capturedAt`.
- `graphify-out/graph.json` flips between pretty and minified serialization, producing ~138k-line
  diffs for a real change of a few hundred edges. Compare parsed node/edge counts, never line counts.
