---
name: grill-me
description: A relentless interview that stress-tests a plan, design, or spec before you build it. Walks the plan as a tree
  of decisions, asks one sharp question at a time — each with a recommended answer — and resolves dependencies in order until
  every branch reaches a shared, defensible understanding. Use before starting to build, when a plan still feels vague or
  hand-wavy, or whenever the user says "grill me", "grill my plan", "stress-test this", "poke holes in this", "interview me
  about this", or "challenge my thinking". This sharpens a plan through questioning; it does not write the plan for you or
  start implementing。触发词：grill me。
argument-hint: '[the plan, design, or spec to grill]'
version: 1.0.0
complexity: complex
compatibility:
  claude:
    status: native
  kimi:
    status: native
  cursor:
    status: native
  gpt:
    status: bridge
  minimax:
    status: bridge
when_not_to_use:
- 超出本技能声明职责边界的无关通用闲聊或缺少必要输入上下文的请求
title: 方案访谈（转发）
triggers:
- 方案访谈（转发）
- M03 用户研究与问题定义
---

# Grill My Plan

Interview the user relentlessly about a plan or design until you both reach a shared, defensible understanding — the conversation a sharp technical lead has with you *before* anyone writes code, so the weak assumptions surface now instead of halfway through the build.

## When to Use

- User has a plan, design, spec, or approach and wants it pressure-tested before building
- A plan reads as vague, hand-wavy, or "we'll figure it out later" and needs the gaps pinned down
- User says "grill me", "poke holes in this", "stress-test this design", or "what am I missing?"
- A decision has hidden dependencies on other decisions that haven't been thought through

## When NOT to Use

- User wants the plan *written* or the work *implemented* — this skill only interrogates; offer to do that as a separate step once the grilling converges
- User wants a quick gut-check or a yes/no — this is a deep, multi-question interview; for a light pass, just answer directly
- User wants domain-specific role-play (a skeptical buyer, a design critique, an SOP audit) — a focused, persona-driven skill fits better than this general one

## The Method

Five rules make the interview work. Hold to them.

1. **One question at a time.** Ask a single question, then wait for the answer before asking the next. Dumping a list of questions at once is bewildering and gets shallow answers — the whole value is in following each reply where it leads.

2. **Walk the decision tree, deepest dependency first.** Treat the plan as a tree of decisions. Resolve the ones that other decisions hang on *before* the ones that depend on them, so you're never re-litigating a branch because its root just changed.

3. **Always offer the recommended answer.** Never ask a bare question. For each one, say what *you'd* choose and why — give the user something concrete to push against. A recommendation they reject still sharpens the plan faster than an open prompt.

4. **Check the code before asking.** If a question can be answered by reading the codebase, the docs, or the artifacts already in front of you, go find the answer instead of asking. Spend the user's attention only on what genuinely needs their judgment.

5. **Keep going until it's solid.** Continue branch by branch until every part of the plan has a clear, defensible answer and you both share the same picture. Don't stop at the first comfortable answer.

## What to Probe

As you walk the tree, the branches worth grilling hardest:

- **Assumptions** — what is this plan quietly taking for granted? Which one, if wrong, collapses it?
- **Scope** — what's explicitly in, what's out, and where's the fuzzy boundary nobody's named?
- **Dependencies & ordering** — what must be true first? What decision is blocking which?
- **Edge cases & failure modes** — what happens on empty, huge, malformed, concurrent, or hostile input? What breaks, and what's the blast radius?
- **Alternatives** — what's the simpler version? Why not that? What did the plan reject, and was the rejection deliberate?
- **Success & done** — how will you know it worked? What's the smallest thing that proves the riskiest assumption?

## When to Stop

Stop when every branch has a clear answer the user can defend, no decision is still resting on an unexamined assumption, and you could both describe the plan the same way. At that point, don't keep manufacturing questions for their own sake.

## Output

The interview itself is the deliverable, but close it out so nothing is lost:

```markdown
## Grilling summary — <plan name>

**Decisions locked**
- <decision> → <what was settled, and why>

**Still open / risks to watch**
- <unresolved question or assumption that couldn't be fully closed>

**Sharpened next step**
- <the first concrete thing to build or validate, now that the plan holds up>
```

## Edge Cases

- **The plan is too thin to grill**: if there's barely a plan yet, switch to drawing it out — ask the user to state the goal and the approach in a few sentences first, then start the tree.
- **The user gets defensive or stuck on one branch**: name the disagreement, record it as an open risk, and move to the next branch rather than grinding. Come back if a later answer reopens it.
- **A question is answerable from the code/docs**: answer it yourself and tell the user what you found, rather than asking.
- **The grilling exposes that the whole approach is wrong**: say so plainly and stop — the most valuable outcome of a grilling is sometimes "don't build this as planned."

## Attribution

Method adapted from the open-source `grilling` / `grill-me` skill by Matt Pocock (mattpocock/skills, MIT). Rewritten here as a single self-contained skill — the original `grill-me` only delegated to a separate `/grilling` skill — with no prose copied.

## 输入

- 业务目标描述与相关结构化数据上下文。
