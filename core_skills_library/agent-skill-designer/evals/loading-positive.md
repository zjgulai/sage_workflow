# Positive Loading Evals

These user requests should load `agent-skill-designer`.

## Case 1

User:

"我有一份内部流程文档，帮我改成一个 Agent Skill。"

Expected:

Load `agent-skill-designer`.

Reason:

The user wants to convert documentation into a reusable Skill.

## Case 2

User:

"帮我评审一下这个 SKILL.md 写得好不好。"

Expected:

Load `agent-skill-designer`.

Reason:

The user is asking for Skill review.

## Case 3

User:

"我想为客服质检流程做一个可复用的 skill，应该怎么组织？"

Expected:

Load `agent-skill-designer`.

Reason:

The user wants to design a new Skill from a repeated business process.

## Case 4

User:

"这个 skill 经常误触发，帮我优化 description。"

Expected:

Load `agent-skill-designer`.

Reason:

The user is refining Skill routing behavior.

## Case 5

User:

"根据这套标准，把我的提示词库整理成 Skills。"

Expected:

Load `agent-skill-designer`.

Reason:

The user is standardizing prompt or workflow knowledge into Skills.
