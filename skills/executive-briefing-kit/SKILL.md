---
name: executive-briefing-kit
description: Framework for packaging competitive updates into executive-ready narratives and action plans。触发词：executive briefing
  kit。
version: 1.0.0
complexity: minimal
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
title: 竞品高管简报套件
triggers:
- 竞品高管简报套件
- research-selection
---

# Executive Briefing Kit Skill

## When to Use
- Preparing board/ELT updates on competitive threats and market shifts.
- Summarizing key intel for quarterly business reviews or deal war rooms.
- Aligning cross-functional leaders on immediate actions + investments.

## Framework
1. **Story Arc** – context, signal summary, threat/opportunity framing, recommended plays.
2. **Evidence Layer** – data, quotes, visuals, scorecards, customer anecdotes.
3. **Action Register** – decisions required, owner, due date, confidence level, resource ask.
4. **Escalation Hooks** – highlight urgent risks, exec sponsors, and escalation paths.
5. **Follow-up Cadence** – timeline for progress updates, KPI tracking, and retrospectives.

## Templates
- One-page exec brief + appendix outline.
- Slide template with signal cards, impact matrix, and action tracker.
- Decision log template for recording commitments + rationale.

## Tips
- Lead with business impact before diving into tactical intel.
- Include “what we need from you” explicitly to unlock fast decisions.
- Use with `analyze-competitive-landscape` and `build-battlecard-suite` for cohesive storytelling.

---

## 输入

- 业务目标描述与相关结构化数据上下文。


## 输出

- 结构化分析结果、边界说明与可执行行动建议。
