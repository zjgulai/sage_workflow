# AGENTS.md

> Single source of truth for repository architecture, scale, commands, and governance rules: see [`CLAUDE.md`](./CLAUDE.md).

## Agent Runtime Notes (Codex / Multi-Agent)

1. Follow all repository layout, Universal Skill Schema, and Runtime Registry fail-closed rules defined in [`CLAUDE.md`](./CLAUDE.md) and [`docs/repo-layout.md`](./docs/repo-layout.md).
2. Before modifying Skill discovery, graph composition, runtime policy, or activation, read [`docs/architecture/skill-graph-s0-s6-assessment.md`](./docs/architecture/skill-graph-s0-s6-assessment.md).
3. Never hand-edit generated files (`layout/skill_runtime_registry.yaml`, `layout/graph-testing/graph-edge-map-normalized.csv`); always run the sync and validation gates listed in [`CLAUDE.md`](./CLAUDE.md).
