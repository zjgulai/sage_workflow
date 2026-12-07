---
name: battlecard-library
description: Template system for building, tagging, and distributing competitive battlecards。触发词：battlecard library。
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
title: 竞品战卡库
triggers:
- 竞品战卡库
- research-selection
---

# Battlecard Library Skill

## When to Use
- Creating/updating battlecards for new competitors.
- Packaging objection handling + differentiation guidance for field teams.
- Tracking adoption and freshness of competitive assets.

## Framework
1. **Card Structure** – overview, positioning, landmines, differentiation, trap-setting, proof, offer packaging.
2. **Metadata & Tagging** – segment, persona, stage, product module, last updated, SME, confidence level.
3. **Enablement Hooks** – talk tracks, snippets for sequences, asset links, CRM surfaces, content snippets.
4. **Review Cadence** – SME assignments, refresh schedule, localization requirements.
5. **Analytics** – usage tracking, win rate impact, prioritized backlog.

## Templates
- Battlecard deck/Notion template with modular sections.
- Objection handling table (objection → talk track → asset → confidence).
- Update log spreadsheet capturing date, owner, change summary.

## Tips
- Embed battlecards directly into CRM/workspace surfaces where reps already work.
- Flag trap-setting and landmines clearly to avoid disclosure mistakes.
- Pair with `build-battlecard-suite` command to automate population.

---

## 输入

- 业务目标描述与相关结构化数据上下文。


## 输出

- 结构化分析结果、边界说明与可执行行动建议。
