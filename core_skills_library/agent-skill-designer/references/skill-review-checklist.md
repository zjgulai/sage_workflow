# Skill Review Checklist

Use this checklist when reviewing a new or modified Skill.

## Need

The Skill should exist only if it changes model behavior in a way that cannot be achieved reliably with ordinary prompting or existing global context.

Check:

- Would the agent get this wrong without the Skill?
- Is the knowledge durable enough to maintain?
- Is this duplicating system instructions?
- Is this teaching the model generic knowledge it already has?
- Is the task frequent or important enough to justify context cost?

## Routing

The description should route the Skill precisely.

Check:

- Does the description say when to load, not what the Skill does?
- Is it written in language close to user intent?
- Is it short and specific?
- Could it accidentally capture adjacent tasks?
- Are there negative evals for likely false positives?

## Body Quality

The body should be short, dense, and behavior-changing.

Check:

- Does every sentence pass the "would the agent get this wrong without it?" test?
- Are obvious commands removed?
- Are brittle step-by-step instructions replaced with intent-level guidance?
- Are domain judgments explicit?
- Are gotchas concrete and based on likely or observed failures?

## Progressive Structure

The Skill should use hierarchy instead of stuffing everything into `SKILL.md`.

Check:

- Are long references moved into `references/`?
- Are deterministic procedures moved into `scripts/`?
- Are templates and schemas moved into `assets/`?
- Does the main file tell the agent when to read those files?
- Is the Skill navigable without requiring the model to inspect too many files?

## Evals

The Skill should be evaluated for both loading and task success.

Check:

- Are there positive loading examples?
- Are there negative loading examples?
- Are there boundary cases?
- Are there accessory-file-read examples?
- Are there end-to-end task examples?
- Are changes to the description backed by evals?

## Maintenance Risk

The Skill should not silently degrade other Skills.

Check:

- Does the description overlap with existing Skills?
- Could this Skill load too often?
- Does it contain fast-changing information?
- Does it duplicate global context?
- Are post-launch changes mostly additive gotchas rather than broad rewrites?
