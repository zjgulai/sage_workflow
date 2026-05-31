---
name: agent-skill-designer
description: Load when the user wants to create, refine, review, standardize, or maintain an Agent Skill, especially when converting domain knowledge, workflows, documentation, prompts, or repeated tasks into reusable skill files.
metadata:
  owner: agent-platform
  purpose: improve skill quality, routing precision, context efficiency, and maintainability
---

## Purpose

Use this Skill to help design, refine, review, or maintain Agent Skills.

A Skill is not ordinary documentation and not ordinary software. It is a compact, progressively loadable context package that changes agent behavior in specific situations. Optimize for correct loading, high signal per token, clear behavioral guidance, and useful gotchas.

## Core Principle

Every sentence in a Skill must pass this test:

Would the agent likely get this wrong, behave inconsistently, or miss important domain judgment without this sentence?

If not, remove it.

## When Creating a Skill

Start from the user intent and failure modes, not from the available documentation.

Before writing the Skill body, identify:

- What user requests should trigger this Skill
- What adjacent requests should not trigger it
- What the model already knows and should not be taught again
- What the model usually gets wrong without special context
- What durable domain judgment, workflow preference, or internal convention must be preserved

Do not create a Skill for generic commands, common tool usage, system-prompt duplication, or information that changes faster than it can be maintained.

## Description Rules

The description is a routing trigger, not a feature summary.

Prefer descriptions that begin with "Load when..." and describe the user’s intent in language close to real user requests.

Good descriptions mention when the Skill should load. Bad descriptions merely explain what the Skill contains.

Keep the description short, dense, and specific. Avoid broad wording that may steal traffic from adjacent Skills.

## Body Rules

Write for a capable model, not for a beginner human.

Do not list obvious commands, generic steps, or common knowledge. Replace brittle step-by-step instructions with intent-level guidance that leaves room for robust execution.

Prefer:

"Cherry-pick the commit onto a clean branch. Resolve conflicts preserving intent. If it cannot land cleanly, explain why."

Avoid:

"Run git log, then git checkout main, then git checkout -b ..., then git cherry-pick ..."

The Skill body should contain only high-value behavioral guidance, domain preferences, constraints, decision rules, and known failure cases.

## Progressive Loading Rules

Keep `SKILL.md` short and high-signal.

Move conditional, heavy, or rarely needed information into accessory files:

- Use `scripts/` for deterministic logic the agent would otherwise reinvent.
- Use `references/` for heavy domain rules, API notes, legal or technical references, or long troubleshooting material.
- Use `assets/` for templates, schemas, examples, and reusable output formats.
- Use `config.json` for first-run setup or persistent user preferences.

Tell the agent when to read accessory files instead of loading everything by default.

## Gotchas

Gotchas are often the most valuable part of a Skill.

Add gotchas when the agent fails, overgeneralizes, loads the wrong Skill, misses a required file, or confuses adjacent domains.

Prefer concrete negative guidance:

- Do not load this Skill for general explanations unless the user wants to create or modify a Skill.
- Do not copy human documentation directly into a Skill.
- Do not include basic tool commands unless the command sequence encodes non-obvious domain judgment.
- Do not broaden the description after launch without adding positive and negative loading evals.
- Do not put fast-changing external details into the Skill body.

## Evaluation Requirements

Write evals before or alongside the Skill.

At minimum, include:

- Positive loading examples
- Negative loading examples
- Boundary cases for adjacent domains
- Cases where accessory files should be read
- End-to-end examples showing whether the final behavior improved

When reviewing a Skill, check both task quality and routing quality. A Skill that solves one task but loads too often can degrade the entire agent system.

## Maintenance Rules

Treat Skills as append-mostly.

After launch, prefer adding gotchas and evals over rewriting the description. The description controls routing, so changing it can cause action-at-a-distance regressions.

Maintenance loop:

1. If the agent fails within the domain, add a gotcha.
2. If the Skill loads off target, tighten the description and add negative evals.
3. If the Skill fails to load when needed, add real user phrasing and positive evals.
4. If global instructions change, remove duplicated or conflicting Skill content.

## Output Behavior

When helping the user create or refine a Skill, produce:

1. A proposed folder structure
2. A concise `SKILL.md`
3. Any needed accessory files
4. Positive and negative eval examples
5. A short explanation of what was kept, removed, and moved into accessory files

Favor practical, copyable files over abstract advice.
