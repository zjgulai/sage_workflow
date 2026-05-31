# Negative Loading Evals

These user requests should not load `agent-skill-designer`.

## Case 1

User:

"什么是 git cherry-pick？"

Expected:

Do not load `agent-skill-designer`.

Reason:

The user is asking for a general technical explanation, not creating or refining a Skill.

## Case 2

User:

"帮我写一个客服质检报告。"

Expected:

Do not load `agent-skill-designer`.

Reason:

The user wants the task output itself, not a reusable Skill for the task.

## Case 3

User:

"总结这篇关于 Agent Skill 的文章。"

Expected:

Do not load `agent-skill-designer`.

Reason:

Summarization alone does not require creating, reviewing, or maintaining a Skill.

## Case 4

User:

"给我一份 Markdown 文档模板。"

Expected:

Do not load `agent-skill-designer`.

Reason:

A generic document template request is not necessarily a Skill design request.

## Case 5

User:

"解释一下什么是智能体。"

Expected:

Do not load `agent-skill-designer`.

Reason:

The user is asking for a concept explanation, not Skill construction.
