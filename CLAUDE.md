# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Repository Overview

This is `lute_skills_starlink`, a mixed Skill engineering and product repository. It maintains a production Skill library, a structured layout index, routing rules, and a Cross-Border Growth OS frontend/backend MVP.

The repository still supports the closed-loop workflow for Skill creation, quality evaluation, and optimization. It also exposes the structured Skill assets through a FastAPI backend and a Next.js frontend for catalog search, workflow routing, and product-facing demos.

### Repo Layout (single source of truth)

All top-level directories have authoritative positioning in `docs/repo-layout.md`. Key rules:

- `skills/` — production-ready Skills only
- `under_review_skill/` — incubation; promote to `skills/` after meeting README's promotion bar
- `core_skills_library/` — strategy notes, methodology references, external skills awaiting review (not routable)
- `docs/` — specs (Universal Skill Schema, naming, layout, deprecation)
- `layout/` — governance artifacts (CSV, master_index, routing, sync scripts)
- `archive/` — deprecated Skills (create as needed)

Before adding a new file, consult the decision tree in `docs/repo-layout.md`.

### Core Components

| Component | Path | Purpose |
|-----------|------|---------|
| lute-skills-creator | `skills/lute-skills-creator/` | Create standardized Skills with Iron Law Testing and CSO optimization |
| lute-skills-eval | `skills/lute-skills-eval/` | Six-dimension quality evaluation |
| lute-skills-opt | `skills/lute-skills-opt/` | Automatic optimization based on evaluation reports |
| Cross-Border Growth OS backend | `src/backend/` | Read-only Skill catalog, workflows, routing rules, and intent routing API |
| Cross-Border Growth OS frontend | `src/frontend/` | Next.js app for product overview, command center, workflow planner, and Skill catalog |

### Current Product Status

Implemented:
- `/`
- `/app`
- `/app/workflows`
- `/app/skills`

Not yet implemented:
- `/app/run`
- `/app/reports/:id`
- uploads
- `workflow_run`, `job`, and `report` persistence
- real `SkillRunner` execution

The authoritative project current-state index is `docs/workflows/workflow-project-current-state-index-stable.md`.
The authoritative product status document is `docs/product/product-status-cross-border-growth-os-stable.md`.

## Skill Structure

Each Skill follows the Universal Skill Schema. **目录规范的单一权威源是 `docs/universal-skill-schema.md` 的"目录与文件规范"章节**，本文不重复定义优先级，仅给出形态：

```
skill-name/
├── SKILL.md              # required
├── README.md             # recommended
├── .skill-meta/
│   └── manifest.yaml     # recommended
├── references/           # optional (complex 级别推荐)
├── scripts/              # optional
├── examples/             # optional
├── tests/                # optional
└── assets/               # optional
```

任何关于"必须/推荐/可选"的语义冲突，以 `docs/universal-skill-schema.md` 为准。

### SKILL.md Frontmatter Template

```yaml
---
name: skill-name-in-kebab-case
description: |
  [Function description] + [When to use] + [Trigger words]
  Use when user mentions "keyword1", "keyword2", or requests "specific action".
version: "1.0.0"
complexity: "standard"  # minimal | standard | complex
compatibility:
  claude: { status: "native" }
  kimi: { status: "native" }
  cursor: { status: "native" }
  gpt: { status: "bridge", limitations: ["Progressive Disclosure needs simulation"] }
  minimax: { status: "bridge", limitations: ["Chinese optimization needed"] }
---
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

### Quality Gates

```bash
(cd src/backend && uv run pytest)
python3 -m pytest tests/layout
find skills -path '*/tests/test_*.py' -type f -print0 \
  | sort -z \
  | xargs -0 python3 -m pytest
python3 layout/scripts/validate_graph_consistency.py
python3 layout/scripts/sync_skills.py --dry-run
python3 layout/scripts/sync_master_index.py --dry-run
(cd src/frontend && pnpm typecheck && pnpm build && pnpm test:e2e)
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
- ✅ Good: "Process PDF extraction. Use when user mentions 'PDF to Word', 'extract PDF text'."
- ❌ Bad: "You can use this skill to process PDFs"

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

## Important Files

- `docs/universal-skill-schema.md` - Complete schema specification
- `docs/workflows/workflow-project-current-state-index-stable.md` - Current project status, evidence boundary, quality baseline, and next execution order
- `docs/product/product-status-cross-border-growth-os-stable.md` - Current product implementation status
- `skills/lute-skills-creator/references/step-by-step-guide.md` - Detailed 10-step creation process
- `skills/lute-skills-creator/references/iron-law-testing.md` - Iron Law methodology
- `skills/lute-skills-creator/references/cso-optimization.md` - CSO optimization guide
- `layout/skills_structure.csv` - Skills cheetsheet with all skills metadata

## Writing Style Rules

1. **Use imperative voice**: "Run the script" not "You should run the script"
2. **Be specific in descriptions**: Include trigger words and conditions
3. **No second person**: Avoid "you", "your", "you should", "you can"
4. **Keep SKILL.md concise**: Move detailed content to `references/`
5. **Include When Not to Use**: Prevents over-triggering
