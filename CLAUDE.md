# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Repository Overview

This is **路特星链 (lute-skills-create)**, a Skill productivity toolkit for Claude Code that provides a complete closed-loop workflow for Skill creation, quality evaluation, and optimization. It follows the **Universal Skill Schema** standard and supports the core alliance (Claude + Kimi + Cursor) with bridging for GPT/MiniMax.

**Current Scale**:
- **Script Engine**: 81/81 executable skills, 250 Python files, 46K+ lines
- **Backend**: FastAPI with 30 Python files, 33 endpoints, SQLite persistence, SkillRunner engine
- **Frontend**: Next.js 15, 12 pages (App Router), D3 force graph, recharts, custom CSS design system
- **Deployment**: Docker Compose (backend + frontend)

### Repo Layout (single source of truth)

All top-level directories have authoritative positioning in `docs/repo-layout.md`. Key rules:

- `skills/` — production-ready Skills only (81 executable)
- `_shared/` — shared pipeline modules imported across skill scripts
- `under_review_skill/` — incubation; promote to `skills/` after meeting README's promotion bar
- `core_skills_library/` — strategy notes, methodology references, external skills awaiting review (not routable)
- `docs/` — specs (Universal Skill Schema, naming, layout, deprecation)
- `assets/` — architecture diagrams and visual resources
- `layout/` — governance artifacts (CSV, master_index, routing, sync scripts)
- `data/` — SQLite database file (runtime persistence)
- `src/` — application source code:
  - `src/backend/` — FastAPI backend (Python)
  - `src/frontend/` — Next.js 15 frontend (TypeScript)
- `archive/` — deprecated Skills (create as needed)

Before adding a new file, consult the decision tree in `docs/repo-layout.md`.

### Core Components

| Component | Path | Purpose |
|-----------|------|---------|
| lute-skills-creator | `skills/lute-skills-creator/` | Create standardized Skills with Iron Law Testing and CSO optimization |
| lute-skills-eval | `skills/lute-skills-eval/` | Six-dimension quality evaluation |
| lute-skills-opt | `skills/lute-skills-opt/` | Automatic optimization based on evaluation reports |

### Infrastructure Components

| Component | Path | Tech | Purpose |
|-----------|------|------|---------|
| Backend API | `src/backend/` | FastAPI + SQLAlchemy | 33 REST endpoints, SQLite persistence, adapter layer |
| Frontend | `src/frontend/` | Next.js 15 App Router | 12 pages, D3 graph, custom CSS design system |
| Docker | `docker-compose.yml` | Docker Compose | Production deployment (backend + frontend) |

## Script Engine

Each executable skill in `skills/<name>/scripts/` follows one of two patterns:
- **`run.py`**: LLM pipeline wrapper (most skills) — reads `_shared/llm_pipeline.py`
- **`core.py`**: Data processing logic — standalone Python module

Shared modules in `skills/_shared/`: `csv_utils.py`, `file_utils.py`, `json_utils.py`, `llm_pipeline.py`, `logging.py`, `excel_utils.py`, `dataframe_utils.py`

## Skill Structure

Each Skill follows the Universal Skill Schema. The single authoritative source for directory/file specs is `docs/universal-skill-schema.md`.

```
skill-name/
├── SKILL.md              # required
├── README.md             # recommended
├── .skill-meta/
│   └── manifest.yaml     # recommended
├── references/           # optional (complex level recommended)
├── scripts/              # optional — present for 81 executable skills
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
lute-skills-eval → YAML report → lute-skills-opt → Auto-fix + Human review → Re-eval
```

Target: Score >= 85, no error issues.

### Backend Architecture
```
FastAPI app (port 8000)
├── app/main.py              # Router registration + CORS + startup
├── app/api/                 # 9 route modules (30 endpoints)
├── app/services/            # SkillIndex, Routing, GraphData, SkillRunner
├── app/models/              # SQLAlchemy ORM (5 models)
├── app/schemas/             # Pydantic request/response schemas
├── app/adapters/            # External API adapters (Amazon, Reddit, YouTube)
└── app/core/                # Config, database init
```

### Frontend Architecture
```
Next.js 15 App Router (port 3000)
├── app/                     # 12 pages (page.tsx)
├── components/layout/       # AppShell, Topbar, Sidebar
├── lib/                     # api.ts, types.ts, constants.ts, hooks.ts
└── app/globals.css          # CSS variables + design system
```

See `docs/architecture/` for detailed architecture documents.

## Important Files

- `docs/universal-skill-schema.md` — Complete schema specification
- `docs/architecture/architecture-frontend.md` — Frontend architecture
- `docs/architecture/architecture-api.md` — API contract documentation
- `skills/lute-skills-creator/references/step-by-step-guide.md` — Detailed 10-step creation process
- `skills/lute-skills-creator/references/iron-law-testing.md` — Iron Law methodology
- `skills/lute-skills-creator/references/cso-optimization.md` — CSO optimization guide
- `layout/skills_structure.csv` — Skills cheatsheet with all skills metadata
- `docker-compose.yml` — Full-stack deployment config

## Writing Style Rules

1. **Use imperative voice**: "Run the script" not "You should run the script"
2. **Be specific in descriptions**: Include trigger words and conditions
3. **No second person**: Avoid "you", "your", "you should", "you can"
4. **Keep SKILL.md concise**: Move detailed content to `references/`
5. **Include When Not to Use**: Prevents over-triggering
