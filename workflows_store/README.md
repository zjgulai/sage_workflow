# `workflows_store/` — Store Workflow Pack Orthogonal Factory

`workflows_store/` is the orthogonal source and deterministic build factory for Sage Store `workflow_pack.v1` deliverables (`asset_kind = "workflow"`, `engine_interface_version = "mcp-v1"`, `permission_tier = "read_only"`).

It is strictly decoupled from local runtime surfaces (`skills/**`, `presets/workflows.json`, `layout/**`, `src/backend/app/data/market_catalog.json`, and `contracts-pin.json`).

## Directory Layout

- `workflows_store/_schemas/` — Authoritative offline Draft 2020-12 schemas and governance locks:
  - `workflow_pack.meta.v1.schema.json` — Pack metadata contract (23 required root keys, specialist seat bounds `AGT-001..050`, locked calculator subset, SHA-256 digests).
  - `workflow_ir.v1.schema.json` — 6-stage deterministic pipeline contract (`input_gate` -> `sanitization` -> `deterministic_compute` -> `expert_reasoning` -> `cleanroom_honesty_gate` -> `deliverable_packager`).
  - `deliverable_view.v1.schema.json` — Closed 8-block view template contract (`verdict_banner`, `kpi_strip`, `data_table`, `chart_spec`, `action_board`, `diff_panel`, `evidence_passport`, `file_downloads`) with RFC 6901 pointer validation and mandatory non-dismissible `evidence_passport`.
  - `store_852_reserved_slugs.json` — Global slug mutex lock snapshot (850 Store skill packs + 8 legacy Store workflows + 1 explicit gap workflow + 8 local preset workflow IDs).
  - *(D04-05 24-rule cleanroom mirror is unified at the single canonical mirror `layout/soul_seller_sanitization_rules.v1.json`, synced and verified against `contracts-pin.json` by `scripts/sync_seller_sanitization_rules.py`.)*
- `workflows_store/_shared/` — Reusable offline validation, dual-layer cleanroom scanning, deliverable view guard, and golden-test smoke runner modules.
- `workflows_store/<slug>/` — Source directory for each Store workflow pack.
- `workflows_store/_dist/` — Deterministic cleanroom distribution output emitted by the compiler.

## 5-File Pack Contract & `golden_eval/` Physical Stripping

Every workflow pack under `workflows_store/<slug>/` contains exactly 5 distributable JSON files plus an optional development-only `golden_eval/` folder:

1. `meta.json` (`workflow_pack.v1`)
2. `workflow_ir.json` (`workflow_ir.v1`)
3. `input.schema.json` (Draft 2020-12, offline, zero remote `$ref`)
4. `output.schema.json` (Draft 2020-12, offline, zero remote `$ref`)
5. `view_template.json` (`sage.deliverable_view.v1`)
6. `golden_eval/` *(source-only; never distributed)* — Desensitized fixtures, expected outputs, `cases.json`, and `rubrics.json` used only by local CI gate V5.

When compiling into `workflows_store/_dist/<slug>/`, `scripts/compile_store_workflow_pack.py` canonically formats the 4 sibling JSON files, stamps their SHA-256 digests into `meta.json["file_sha256"]`, validates all Draft 2020-12 schemas and cleanroom rules (D04-05 24 rules + cross-border cleanroom R01–R10), emits **only those 5 cleanroom JSON files** plus a deterministic `manifest.json` (no timestamps, no host paths), and **physically strips `golden_eval/` and any extraneous files**.

## Global Slug Mutex Lock

Every pack `slug` must match `^[a-z0-9][a-z0-9-]{1,39}$` (maximum 40 characters) and must NOT collide with:

- Any slug in `workflows_store/_schemas/store_852_reserved_slugs.json["reserved_slugs"]` (850 Store skill packs, 8 legacy Store workflows, `cross-site-pricing-retrospective`, and 8 local preset workflow IDs),
- Any local skill directory under `skills/`, or
- Any workflow ID in `presets/workflows.json`.

## CLI Commands

Run all commands from the repository root with `PYTHONPATH=.`:

```bash
# Compile all workflow packs into workflows_store/_dist/
PYTHONPATH=. src/backend/.venv/bin/python scripts/compile_store_workflow_pack.py --all

# Compile a single pack to a custom output directory
PYTHONPATH=. src/backend/.venv/bin/python scripts/compile_store_workflow_pack.py \
  --slug monthly-settlement-reconciliation --out-dir workflows_store/_dist

# Read-only byte-for-byte parity & stripping check against workflows_store/_dist/
PYTHONPATH=. src/backend/.venv/bin/python scripts/compile_store_workflow_pack.py --all --check

# Fail-closed 5-gate verification (V1..V5) including dist parity
PYTHONPATH=. src/backend/.venv/bin/python scripts/verify_store_workflow_pack.py --all --check-dist

# Run unit & negative-injection test suite
PYTHONPATH=. src/backend/.venv/bin/python -m pytest tests/test_store_workflow_pack.py -q
```
