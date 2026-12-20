# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Repository Overview

This is **Sage Store Workflow (lute-skills-create)**, a Skill productivity toolkit for Claude Code covering Skill creation, quality evaluation, and optimization. It follows the **Universal Skill Schema** standard and supports the core alliance (Claude + Kimi + Cursor) with bridging for GPT/MiniMax. Positioning: candidate capability supply backend for Sage standard workflows (production, self-check, mapping, evidence trails); not a workflow runtime, not Store. All outputs are self-tested only (evidence ceiling M2, no independent acceptance); S/L grades are not M grades. Semantic authority is `Sage-Native-soul/docs/contracts/`; do not edit soul from this repo.

**Current Scale**:
- **Skill Catalog**: 259 active Skills (259/259 with complete I/O summaries, 53/53 Sanbao digital employees bridged with installable skills); Runtime Registry recognizes 72 canonical `core.py`/`run.py` entrypoints
- **Sanbao Official Market Feed**: `GET /api/market/v1/skills.json` (`generic-skill-catalog-v1`), `GET /api/market/v1/skills/{id}/SKILL.md` (`<=60K` self-contained UTF-8), `GET /api/market/v1/skills/{id}/bundle.zip` (`<=16` UTF-8 files), and `GET /api/market/v1/presets.json` compiled via `scripts/compile_sanbao_market.py`
- **Runtime Governance**: 262 node rows (78 graph-scoped memberships, 184 quarantined in CATALOG_UNASSIGNED pending semantic assignment — includes the 8 generated orchestration manuals), 84 normalized edges, 17 route rows across 4 named routes; all 72 canonical `core.py`/`run.py` executable entrypoints carry typed input/output contracts, explicit runtime policies, and offline subprocess contract tests with `SkillRunner` enforcement coverage; field-level empirical execution reports remain concentrated in the VOC pilot family
- **Backend**: FastAPI + SQLAlchemy (lifespan + Pydantic V2 ConfigDict), shared BM25+CJK ranker (`skills/_shared/bm25_search.py`), tenant-isolated Workspaces, SQLite persistence, timeout-enforced SkillRunner
- **Frontend**: Next.js 15 App Router, Sanbao Official Storefront (`/market`), 5-level Org/Scenario Explorer, live Diagnostics/Roadmap/Ecosystem telemetry (zero hardcoded mocks), Cmd+K Omnibar
- **Single-Command Gate**: `python3 scripts/gate.py --full`

### Repo Layout (single source of truth)

All top-level directories have authoritative positioning in `docs/repo-layout.md`. Key rules:

- `skills/` — 259 active catalog entries; 8 of them (`skills/workflow-*`) are generated orchestration manuals rendered from `presets/workflows.json` by `scripts/build_workflow_skills.py` — never hand-edit them, change the JSON and re-run `python3 scripts/build_workflow_skills.py`; Agent execution activation additionally requires Runtime Registry contract/policy gates
- `_shared/` — shared pipeline modules imported across skill scripts
- `under_review_skill/` — incubation; promote to `skills/` after meeting README's promotion bar
- `core_skills_library/` — strategy notes, methodology references, external skills awaiting review (not routable)
- `docs/` — specs (Universal Skill Schema, naming, layout, deprecation)
- `assets/` — architecture diagrams and visual resources; also hosts the generated asset registry (`registry.yaml`) and Sanbao source-alignment evidence (`sanbao-alignment.json`) per ADR-0003
- `layout/` — governance artifacts (CSV, master_index, routing, sync scripts)
- `data/` — SQLite database file (runtime persistence)
- `src/` — application source code:
  - `src/backend/` — FastAPI backend (Python)
  - `src/frontend/` — Next.js 15 frontend (TypeScript)
- `archive/` — deprecated Skills (create as needed)

Before changing Skill discovery, graph composition, runtime policy, or activation, read `docs/architecture/skill-graph-s0-s6-assessment.md` for the current evidence grade, blockers, and execution order.

Before adding a new file, consult the decision tree in `docs/repo-layout.md`.

### Core Components

| Component | Path | Purpose |
|-----------|------|---------|
| lute-skills-creator | `skills/lute-skills-creator/` | Create standardized Skills with Iron Law Testing and CSO optimization |
| lute-skills-eval | `skills/lute-skills-eval/` | Six-dimension quality evaluation (prompt-level method; scoring loop, no code engine) |
| lute-skills-opt | `skills/lute-skills-opt/` | Optimization strategies from evaluation reports (prompt-level; human-in-the-loop, no auto-fix engine) |

### Infrastructure Components

| Component | Path | Tech | Purpose |
|-----------|------|------|---------|
| Backend API | `src/backend/` | FastAPI + SQLAlchemy | 90 REST endpoints across 18 route modules, SQLite persistence, adapter layer |
| Frontend | `src/frontend/` | Next.js 15 App Router | 20 pages, D3 graph, custom CSS design system |
| Docker | `docker-compose.yml` | Docker Compose | Production deployment (backend + frontend) |

## Script Engine

Each executable skill in `skills/<name>/scripts/` follows one of two patterns:
- **`run.py`**: LLM pipeline wrapper (most skills) — reads `_shared/llm_pipeline.py`
- **`core.py`**: Data processing logic — standalone Python module

Shared modules in `skills/_shared/` (current, 2026-12-14): `llm_pipeline.py`, `s5_contract_harness.py`, `data_validator.py`, `ecom_kpi.py`, `graph_algo.py`, `json_schema_validator.py`, `bm25_search.py`, `market_compiler.py`, `quality_doctor.py`, `security_spector.py`, `batch_refinery.py`, `xpert_eval_harness.py` (plus test modules)

## Skill Structure

Each Skill follows the Universal Skill Schema. The single authoritative source for directory/file specs is `docs/universal-skill-schema.md`.

```
skill-name/
├── SKILL.md              # required
├── README.md             # recommended
├── .skill-meta/
│   └── manifest.yaml     # recommended
├── references/           # optional (complex level recommended)
├── scripts/              # optional — 72 Skills currently expose a canonical core.py/run.py entrypoint
├── examples/             # optional
├── tests/                # optional
└── assets/               # optional
```

## Common Commands

### Skill Validation

```bash
# Validate a skill structure
python skills/lute-skills-creator/scripts/validate-skill.py ./path/to/skill

# With strict mode (warnings as errors)
python skills/lute-skills-creator/scripts/validate-skill.py ./path/to/skill --strict

# JSON output for automation
python skills/lute-skills-creator/scripts/validate-skill.py ./path/to/skill --json
```

### Model Conversion

```bash
# Convert skill for GPT format
python skills/lute-skills-creator/scripts/convert-for-model.py ./path/to/skill --target gpt

# Convert skill for MiniMax format
python skills/lute-skills-creator/scripts/convert-for-model.py ./path/to/skill --target minimax
```

### Skill Management

```bash
# Sync skills structure CSV
python layout/scripts/sync_skills.py

# Normalize runtime graph maps and compile the fail-closed Registry
python layout/scripts/sync_graph_runtime_maps.py
python layout/scripts/sync_runtime_registry.py

# Run the complete local governance gate
python layout/scripts/validate_graph_consistency.py
python layout/scripts/evaluate_skill_discovery.py --validate
python layout/scripts/evaluate_skill_discovery.py \
  --benchmark layout/benchmarks/voc-comment-analysis-fixtures.yaml \
  --validate
python layout/scripts/evaluate_skill_graph_scales.py --require-s0
python layout/scripts/evaluate_voc_execution_quality.py --check
python layout/scripts/validate_voc_execution_review.py --check
python -m unittest skills._shared.test_json_schema_validator -v
python -m unittest discover -s skills/cbec-customer-voice-analyzer/tests -p 'test_contract.py' -v
python -m unittest discover -s skills/da-voc-sentiment-analyzer/tests -p 'test_contract.py' -v
python -m unittest discover -s skills/voc-single-post-intelligence-mining/tests -p 'test_contract.py' -v
python -m unittest discover -s skills/da-social-sentiment-tracker/tests -p 'test_contract.py' -v
python -m unittest discover -s layout/scripts/tests -p 'test_*.py' -v
npx --yes pyright@1.1.411 \
  layout/scripts/sync_graph_runtime_maps.py \
  layout/scripts/sync_runtime_registry.py \
  layout/scripts/evaluate_skill_discovery.py \
  layout/scripts/evaluate_voc_execution_quality.py \
  layout/scripts/validate_voc_execution_review.py \
  layout/scripts/evaluate_skill_graph_scales.py \
  layout/scripts/validate_graph_consistency.py \
  layout/scripts/tests/test_runtime_governance.py
```

### Backend (development)

```bash
# Start backend server
cd src/backend && python -m uvicorn app.main:app --reload

# Start frontend dev server
cd src/frontend && npm run dev

# Full stack with Docker
docker compose up --build
```

## Key Principles

### 1. Iron Law Testing (RED → GREEN → REFACTOR → PUBLISH)

Before creating a Skill, verify that agents fail without it:
- **RED**: Establish baseline failure without the Skill
- **GREEN**: Minimum fix to make it work
- **REFACTOR**: Harden the closed-loop
- **PUBLISH**: Release after passing tests

### 2. CSO (Context-Sensitive Optimization)

Description should describe **trigger conditions**, not workflow:
- Good: "Process PDF extraction. Use when user mentions 'PDF to Word', 'extract PDF text'."
- Bad: "You can use this skill to process PDFs"

### 3. Progressive Disclosure

```
Metadata (YAML frontmatter) → SKILL.md Body → Resources
(Always loaded)            → (On trigger)  → (On demand)
```

### 4. Complexity Levels

| Level | Max Length | References | Use Case |
|-------|------------|------------|----------|
| minimal | < 2000 chars | Not needed | Simple tasks |
| standard | < 4000 chars | Optional | Most skills |
| complex | < 8000 chars | Recommended | Complex workflows |

## Quality Gates (Publishing Requirements)

Before publishing, ensure:
- [ ] `name` is kebab-case (lowercase, hyphens, no underscores)
- [ ] `description` contains function + trigger conditions + trigger words
- [ ] `complexity` is declared and length is compliant
- [ ] No XML tags (`< >`) in description
- [ ] Uses imperative voice (no "you should")
- [ ] Score >= 85 from `lute-skills-eval`
- [ ] No error-level issues from validation

## Skill Types

| Type | Definition | Test Strategy |
|------|------------|---------------|
| **Technique** | Clear step-by-step method | New scenario execution tests |
| **Pattern** | Thinking framework or decision model | Attribution tests |
| **Reference** | Searchable knowledge base | Retrieval + application tests |

## Architecture Notes

### Skill Creation Workflow
1. **Phase 0**: Methodology audit (homogenization detection + competitive moat assessment)
2. **Phase 1**: Requirements analysis (use cases, trigger words, skill type)
3. **Phase 2**: Architecture design (complexity level selection)
4. **Phase 3**: Iron Law RED (verify failure without skill)
5. **Phase 4**: Write SKILL.md (frontmatter + body)
6. **Phase 5**: Iron Law GREEN (minimum fix)
7. **Phase 6**: Add resources (scripts/, references/, examples/)
8. **Phase 7**: Validation
9. **Phase 8**: Iron Law REFACTOR (stress testing)
10. **Phase 9**: Evaluation → Optimization loop

### Eval-Opt Loop

```
lute-skills-eval (六维评分，提示词级) → 报告 → lute-skills-opt (修复策略 + 人工执行回环) → Re-eval
```

Prompt-level loop: no scoring engine or auto-fix code exists yet (both skills share one 50-line `validate-skill.py` copy); treat reports as LLM guidance, apply fixes manually.

Target: Score >= 85, no error issues.

### Backend Architecture
```
FastAPI app (port 8000)
├── app/main.py              # Router registration + CORS + startup
├── app/api/                 # 18 route modules (90 endpoints)
├── app/services/            # SkillIndex, Routing, GraphData, SkillRunner
├── app/models/              # SQLAlchemy ORM (15 models)
├── app/schemas/             # Pydantic request/response schemas
├── app/adapters/            # External API adapters (Amazon, Reddit, YouTube)
└── app/core/                # Config, database init
```

### Frontend Architecture
```
Next.js 15 App Router (port 3000)
├── app/                     # 20 pages (page.tsx)
├── components/layout/       # AppShell, Topbar, Sidebar
├── lib/                     # api.ts, types.ts, constants.ts, hooks.ts
└── app/globals.css          # CSS variables + design system
```

See `docs/architecture/` for detailed architecture documents.

## Weekly Retro

每周复盘产物落在 `docs/reviews/lute-week-retro-<YYYYMMDD>.md`，按 `week-retro-loop` skill 的七步规程产出，并回写一条 nmem 指针记忆。

| 日期 | 文件 | 核心结论 |
|---|---|---|
| 2026-11-02 | `docs/reviews/lute-week-retro-20261102.md` | 118 个改动里仅 3 个属本周，其余为未提交积压；下一批应先落盘/提交/推送，暂不加治理 |

## Important Files

- `docs/universal-skill-schema.md` — Complete schema specification
- `docs/architecture/architecture-skill-runtime-governance.md` — Runtime Registry, Agent activation gates, and execution roadmap
- `docs/architecture/architecture-frontend.md` — Frontend architecture
- `docs/architecture/architecture-api.md` — API contract documentation
- `skills/lute-skills-creator/references/step-by-step-guide.md` — Detailed 10-step creation process
- `skills/lute-skills-creator/references/iron-law-testing.md` — Iron Law methodology
- `skills/lute-skills-creator/references/cso-optimization.md` — CSO optimization guide
- `layout/skills_structure.csv` — Skills cheatsheet with all skills metadata
- `layout/skill_runtime_registry.yaml` — Generated fail-closed runtime projection; do not edit directly
- `docs/reviews/capability-map-and-backlog-20261214.md` — 能力图谱与待办总账（2026-12-14 实测快照）
- `docker-compose.yml` — Full-stack deployment config

## Writing Style Rules

1. **Use imperative voice**: "Run the script" not "You should run the script"
2. **Be specific in descriptions**: Include trigger words and conditions
3. **No second person**: Avoid "you", "your", "you should", "you can"
4. **Keep SKILL.md concise**: Move detailed content to `references/`
5. **Include When Not to Use**: Prevents over-triggering
