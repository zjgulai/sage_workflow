# Boundary Cases

These examples test whether the Skill loads only when the user’s intent is specifically about Skill design, refinement, review, or maintenance.

## Case 1

User:

"帮我把这个 SOP 变得更适合 AI 执行。"

Expected:

Load `agent-skill-designer` only if the user wants a reusable Skill or modular agent instruction. If they only want a rewritten SOP, do not load.

Reason:

The request may be about Skill creation, but may also be ordinary writing assistance.

## Case 2

User:

"帮我优化这个提示词，让模型更稳定。"

Expected:

Load `agent-skill-designer` only if the user asks to package it as a Skill or reusable agent capability.

Reason:

Prompt optimization overlaps with Skill design but is not always Skill design.

## Case 3

User:

"我们每周都要做一次同样的运营复盘，能不能自动化？"

Expected:

Load `agent-skill-designer` if the answer involves creating a reusable Skill for repeated workflow execution.

Reason:

Repeated durable business processes are good Skill candidates.

## Case 4

User:

"帮我整理一套 AI 工作流规范。"

Expected:

Load `agent-skill-designer` only if the output is intended to become Agent Skills or reusable modular instructions.

Reason:

General workflow documentation is adjacent but distinct.

## Case 5

User:

"这个 Skill 主文件太长了，帮我拆分。"

Expected:

Load `agent-skill-designer`.

Reason:

The user is applying progressive loading and Skill hierarchy principles.
