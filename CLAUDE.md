# CLAUDE.md

This file gives repo-specific guidance for agents working in `lute_skills_starlink`.

## Repository Role

`lute_skills_starlink` is a Skill governance repository. It manages active skills, incubation skills, layout indexes, graph references, evidence packages, and workflow gates.

Current verified baseline:

- Remote baseline: `origin/main` commit `05b068d363c424da1038c2da00849b6953d75412`
- Active skills: 74
- Layout source of truth: `layout/skills_structure.csv`
- Open task register: `docs/workflows/workflow-project-open-task-register-stable.md`

## Key Directories

| Path | Purpose |
|---|---|
| `skills/` | Active production skill directories |
| `under_review_skill/` | Incubation area |
| `layout/` | CSV source of truth, master index, routing rules, graph validators |
| `docs/workflows/` | Stable workflow plans, evidence package reports, and governance registers |
| `archive/` | Historical or deprecated assets |
| `tests/layout/` | Repository-level governance smoke tests |

## Required Verification

Use these gates before claiming repository-level changes are complete:

```bash
python3 -m pytest tests/layout --maxfail=1
python3 -m py_compile layout/scripts/*.py tests/layout/*.py
python3 layout/scripts/sync_skills.py --repo-root . --dry-run
python3 layout/scripts/sync_master_index.py --repo-root . --dry-run
python3 layout/scripts/validate_graph_consistency.py
```

For evidence-governance changes, also run the relevant strict gate:

```bash
python3 layout/scripts/plan_production_readonly_evidence.py --root . --strict
python3 layout/scripts/build_l3_readonly_evidence_registry.py --root . --strict
python3 layout/scripts/plan_l3_batch3_candidate_strategy.py --root . --strict
python3 layout/scripts/build_l3_batch3_manifest_preflight_sop.py --root . --strict
python3 layout/scripts/plan_l4_authorization_boundary.py --root . --strict
python3 layout/scripts/plan_historical_skill_name_governance.py --root . --strict
```

## Evidence Rules

- `L2-fixture-or-dry-run` is not production proof.
- Batch3 manifest-only validation does not prove the referenced export exists.
- Fixture collector output is not a true user export and must not be promoted to `L3-production-read-only`.
- L4 claims require explicit authorization plus execution logs.
- Do not claim provider calls, external system reads, live sends, production writes, or customer approval unless a fresh artifact proves that exact action.

## Git / PR Guidance

- Do not work in the main checkout if it is dirty or diverged. Create an isolated worktree from `origin/main`.
- Use narrow PRs for reviewable changes.
- Keep PR #2 as a historical draft/index branch unless a fresh triage proves a residual change should be extracted.
- If GitHub connector actions return `404`, use `gh` fallback.

## Documentation Guidance

- New stable Markdown belongs in `docs/workflows/` and needs YAML frontmatter.
- Prefer updating existing entry docs over adding parallel plans.
- Mark historical metrics as historical; do not present old counts as current.
- Keep docs-only, fixture-only, read-only, live side effect, and approval boundaries explicit.
