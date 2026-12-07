---
name: research-brief-blueprint
description: Standard template + checklist for scoping market research projects。触发词：research brief blueprint。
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
title: 调研简报蓝图
triggers:
- 调研简报蓝图
- research-selection
---

# Research Brief Blueprint Skill

## When to Use
- Kicking off any market research or insights program.
- Aligning stakeholders on objectives, hypotheses, timelines, and deliverables.
- Auditing vendor proposals or internal requests for completeness.

## Framework
1. **Business Question** – decisions to inform, stakeholders, success metrics.
2. **Audience & Sample** – personas, geos, quotas, existing panels, exclusion criteria.
3. **Methods & Sources** – qualitative, quantitative, desk, experimentation, telemetry.
4. **Logistics** – budget, timeline, approvals, compliance considerations.
5. **Deliverables** – format, fidelity, access model, follow-up cadence.

## Templates
- Brief doc (Notion/Doc) with structured sections + prompts.
- Intake form or ticket template for repeating the process at scale.
- Executive summary format to socialize scope before kickoff.

## Tips
- Capture "out of scope" explicitly to avoid scope creep.
- Tie every method to a decision owner to keep studies focused.
- Pair with `run-market-landscape-study` and `launch-quantitative-survey` to auto-populate briefs.

---

## 输入

- 业务目标描述与相关结构化数据上下文。


## 输出

- 结构化分析结果、边界说明与可执行行动建议。
