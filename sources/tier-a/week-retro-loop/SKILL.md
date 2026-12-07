---
name: week-retro-loop
description: Run a weekly retrospective that ends in a written artifact — establish the real time window, verify state with live commands, mine prior sessions for pitfalls, and emit a retro file plus a next-batch plan. Use when the user asks 回顾/复盘本周会话任务, 盘点未完成, 沉淀坑点转化为 skill 或脚本, or 给出下一批推荐执行方案.
---

# Weekly Retro Loop

## Why this skill exists

The same retro request was issued in **13 parallel sessions across 8 projects on 2026-11-01**,
and in 5+ earlier sessions on mkt53. Every run re-derived the same facts, produced a chat
message, and left nothing behind — so the next session re-derived them again.

The retro is **not done until a file exists**. This skill forces that.

## Hard rules

1. **The output is a file.** Write it before reporting. A retro that lives only in chat is
   not a retro. Put it in the project's own receipt/draft directory following its naming
   convention, and add it to the project's index (README / AGENTS.md / context-pack) if
   that project keeps one.
2. **Establish the real time window before claiming anything happened.** `git diff` shows
   *the last commit's* date, not the change's own date. Cross-check with mtimes:
   ```bash
   git log --since="<week-start>" --pretty=format:'%h|%ad|%s' --date=short
   git status --porcelain | while read -r f; do [ -f "$f" ] && stat -f '%Sm' -t '%Y-%m-%d' "$f"; done | sort | uniq -c
   ```
   If mtimes cluster outside the requested window, say so and treat that work as
   **uncommitted backlog**, not this week's output.
3. **Never trust a written count without re-running the command.** Across the projects
   reviewed this week, self-reported counts were wrong in **every** case: 24 vs 29 memory
   units, 15 vs 14 link types, 27 vs 28 instances, 129 vs 126 self-checks. Re-measure and
   record the command.
4. **Never treat static evidence as runtime evidence.** A source audit, a frozen hash, a
   historical receipt, and a candidate-map test are all *static*. They never satisfy a
   "did it actually run" claim. The reverse also holds: a Gate receipt is not an
   authorization, and an applied ontology is not a populated graph.
5. **A shared service is not your service.** When the target is a shared backend (nmem,
   a common database, a shared server), the isolation boundary is the *service*, not the
   repo. Snapshot sibling state before writing and diff it after. Never probe a sibling
   namespace to learn a field's shape — that is an unauthorized write.
6. **Count the exit code from the process, not from a pipe.** `cmd | head -3` reports the
   status of `head`. Capture the status before piping, or use a subprocess call.
7. **Do not re-verify the same conclusion.** Re-reading the same file to "be sure" burns
   budget and produces no new information. Re-verify only when something changed.
8. **The author of a repair may not certify its closure.** Announcing "all N fixed" is a
   claim that needs a recomputation against the *current* file state by someone who did
   not make the edit — an independent reviewer, or a script whose assertions you then
   paste. A grep count is not that recomputation: "partially-fixed appears 0 times" is
   satisfied by a grep that never searched the right files, and "fixed appears 47 times"
   counts the model's own judgement as evidence.
9. **A subagent's output is an unverified claim, not a fact.** Subagent conclusions are
   default evidence grade L1′. Re-run their measurements locally before quoting them.
   This week a fan-out's "87 internal links" and "66 reciprocal edges" were both
   contradicted by the agent that had spawned it.
10. **Never block a turn waiting on a background job.** Start it, end the turn, and resume
    from the completion notification. Sleeping in the foreground burns the wall clock
    (18 sleeps cost ~2.3 hours in one session) and the timeout will kill it. If the user
    refuses a tool call, change how it is used — do not repeat the same call.

## Procedure

### 1. Scope the window and the footprint

Establish which files, commits, and sessions belong to the window. Record the actual
commands. If there is a parallel session writing the same files, note it — concurrent
writers on one worktree cause lost updates.

### 2. Verify live state, do not read it

For each subsystem the retro will make a claim about, run the real check:

- the project's own gate/lint/test entrypoint;
- the count-bearing queries that the retro will quote;
- the read-side checks that decide whether a feature is wired.

**Install state first.** If a gate fails because dependencies are missing, that is a
different finding from a real gate failure. Do not report a gate failure before confirming
the environment was installed.

### 3. Mine prior sessions for pitfalls — cross-project

Do not rely on this session's memory of the week. Read the actual transcripts. If a session
store is reachable (e.g. an MCP session-history tool), enumerate sessions in the window and
read each one's assistant turns.

For each assistant turn, extract concrete operational pitfalls with a **verbatim quote**.
Then cluster them by **root cause**, not by wording: two findings belong together if a
single check would prevent both. Then verify each cluster adversarially on three lenses —
*does the quote support it*, *is it one root cause*, *is it actionable* — and drop anything
that does not survive.

A pitfall seen in two or more projects is worth a script. A pitfall seen once is worth a
note.

### 4. Convert findings into guards, not prose

Every recurring pitfall should end in something mechanical:

| Pitfall shape | Guard shape |
| --- | --- |
| a claim needs a measured number | a script that prints the number and the command |
| a claim may be overstated | a lint rule over the repo's own documents |
| a shared backend may be written by mistake | a before/after snapshot diff script |
| an order of operations matters | an explicit dependency note in the contract |
| a CLI form differs from the docs | a wrapper script with the correct form |
| one fact is stated in several documents | a single status ledger + a scan that fails when the copies disagree |
| a repair round reports "done" but nobody re-checked | a closure gate: the author may not certify their own repair; a second party recomputes against the current file state |
| a grep count is offered as proof of correctness | an executable assertion per acceptance criterion; keyword counts are never the pass condition |
| a derived file can drift from its source | a freshness check comparing source and derived mtime + hash |
| a script is edited by string replacement before it runs | a parser check (`node --check`) plus a scan for the known high-frequency syntax traps |

Prefer a script **where writing is permitted by the project's current profile** over a
paragraph in a document. A guard that runs is worth more than a rule that is remembered —
but a script written outside the permitted write set is a violation, not a guard. When the
profile restricts writes to a scratch or output directory, put the executable there for
this round and record the promotion (path, test, owner) as an explicit follow-up item.

Do not create a wrapper script that a bare command can bypass. A guard that only works
when someone remembers to call it is a rule, not a guard — for shared backends and other
side-effecting calls, propose a `PreToolUse` hook with a diff and let the user install it.

### 5. Inventory unfinished work against the authoritative source

Find the project's single source of truth for status (an `EXECUTION_TODO`, a ticket
ledger, a task board). Map every unfinished item to an id in that source. A finding with no
id either becomes a new item or gets dropped — it does not float.

Distinguish these states explicitly, because they need different actions:

- **blocked on a decision** — needs a human ruling; write down the options and the
  recommendation.
- **blocked on a dependency** — needs something built first.
- **blocked on missing input** — needs material nobody has produced.
- **done but unverified** — the artifact exists, the evidence does not.

### 6. Write the artifact

Include, in this order: the window and how it was established; pitfalls with evidence
quotes and where they recurred; guards created this round (with paths); unfinished
inventory with blockers mapped to source ids; the next-batch plan with the specific first
action and its verification command; and an explicit "skipped / not checked" section.

### 7. Close the loop in memory

Persist the conclusion so the next session does not re-derive it. If the project has a
memory space, write one entry with the conclusion and the pointer to the retro file. Do not
write counts that will drift — point at the file instead.

## Cross-project nmem traps

Measured on nmem 0.10.111 while reviewing the 2026-10-31 memory-system build wave. These
were hit independently in multiple projects.

- `fs recall` searches **across spaces**. A project-scoped query must use
  `nmem --json m search --space <space>`.
- `ontology apply` defaults to `--scope global`. Always pass `--scope space --space-id`.
- `ontology apply` accepts only five root fields (`objectTypes`, `linkTypes`, `openWorld`,
  `policy`, `seedFromDefaults`). A wrapper envelope returns 422.
- `NMEM_SPACE` pointing at a missing space does **not** fail uniformly. Measured on
  0.10.111:

  | Call | Unknown space | Result |
  | --- | --- | --- |
  | `m search` | `NMEM_SPACE` or `--space` | rc=1, `400: Unknown space` |
  | `spaces show <id>` | any id | rc=1, `Unknown Space name or alias` |
  | `memories list` | `--space-id` | rc=0, `{"memories": [], "total": 0}` — **silent empty** |
  | `context read` | `--space-id` | rc=0, `active_space.primary_space_id` = **`default`**, `warnings: ["Unknown space: …"]` |
  | `working-memory read` | `--space-id` | rc=0, `exists=false`, `space_id` echoed back |
  | `ontology show` | `--space-id` | rc=1, `422: Ontology Space is not registered` |

  So an acceptance check run against the wrong space **does not fail** — it returns a
  plausible empty result or another space's content. Assert the *resolved space*, never
  the exit code: `context read` → `active_space.primary_space_id == <expected>`, and
  assert `warnings` is empty. Do not assert `primary_space_name`; it is `null` on
  0.10.111.
- `fs ls -n 2000` fails with `limit must be in [1, 1000]` — and puts the error **in the
  JSON payload on stdout** with rc=1 and empty stderr. A checker that only reads stdout
  and looks for `entries` will read that as "no results". Cap `-n` at 1000.
- `head -c N` truncates by **bytes**, so Chinese text is cut mid-character (3 bytes per
  character). Use a character-aware slice.
- **`memories add` has no `--pointer` flag.** A pointer kept in a separate field of your
  source data is silently dropped on write. Put the pointer inside the content text
  itself (a `[去哪读]…` suffix works), or re-apply it after writing. Verify by reading
  every record back and checking that a repository path from the pointer is present in
  the stored content.
- **`memories add --labels` merges on update**; `memories update --labels` replaces.
  An upsert that adds a label leaves the old set behind. Use `memories update` when you
  need the label set to match the source exactly.
- **The server lowercases the relation type.** Declaring `ADK_CANDIDATE_REQUIRES_CANDIDATE`
  stores `adk_candidate_requires_candidate`. Compare case-insensitively when checking
  whether an edge already exists, or a re-run creates duplicates.
- **`nmem memories link add` upserts by (source, target)** and ignores the type on an
  existing pair, so re-running a seeding script is safe *once the type comparison is
  case-insensitive*.
- **The server does not validate relation types.** `BOGUS_TEST_TYPE` is accepted and
  stored. Only built-in types render with their own name in `graph expand`; everything
  else is projected as the generic `MEMORY_RELATES_TO`. Do not read a flattened graph
  view as proof that your typed edge was lost — check `memories link list`.
- **`graph expand` flattens custom edge types.** The typed edge exists in the link API
  but the graph projection renders it generically.
- `working-memory read` reports `parsed.focus_areas` as empty in every space, including
  healthy ones. It is a response-shape artifact, not a write-success signal.
- `fs ls` rejects `-n 2000`: rc=1, HTTP 400, `limit must be in [1, 1000]`. This is an
  argument error, not an empty result — reading it as "no data" hides a real failure.
- `rules list` has no `--space` flag (`unexpected argument '--space' found`). Use
  `--scope space` and filter `spaceId` client-side, or read `context read` → `rule_stack.space`.
- `--space-id <missing>` fails **open** (rc=0, silently falls back to `default`) while
  `--space <missing>` fails **closed** (rc=1). Never use bare `--space-id` for a read check.
- The entity wiki is global. Name-matching a sibling project's entity yields their
  entities, not yours.
- **A write must be read back, not assumed.** After `m add`, read the returned id back
  and assert its space. `--space-id` with a typo returns rc=0 and lands in `default`;
  the verification command then hard-codes `--space default` and converts the bug into
  the expected result. Use `nmem-space-bootstrap/scripts/verify-nmem-space.sh <space>
  --expect-space <id>`.
- **A project profile overrides the plugin's proactive-save instruction.** When the
  project forbids writes until authorized, do not "just save it" — see the write
  authorization gate in `nmem-space-bootstrap` §7.

## Traps in the retro process itself

## Traps in the retro process itself

- **A retrospective request can be running in parallel in other sessions on other
  projects.** Check for concurrent sessions before writing shared files, and never write
  to another project's tree.
- **An unreadable attached SOP is not a licence to claim compliance with it.** Record the
  forensic facts (size, `file` output, entropy, container magic, cross-project hashes),
  state that the method came from a verifiable alternative source, and say so in the
  deliverable.
- **A repo-scoped skill has a strict scope allowlist.** A validator may reject any skill
  directory not in the expected set. Put a cross-project skill in the user-level skills
  directory instead of the repo-scoped one.
