---
name: participant-operations-hub
description: Processes and guardrails for recruiting, scheduling, consent, and incentive fulfillment。触发词：participant operations
  hub。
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
title: 调研参与者运营
triggers:
- 调研参与者运营
- research-selection
---

# Participant Operations Hub Skill

## When to Use
- Running qualitative or quantitative studies that require participant coordination.
- Ensuring compliance with privacy, NDAs, and incentive tax regulations.
- Centralizing communications with participants across multiple projects.

## Framework
1. **Recruiting Intake** – capture persona, quota, source, incentive, consent requirements.
2. **Screening & Approval** – automated screeners, manual reviews, and stakeholder sign-off.
3. **Scheduling & Logistics** – calendars, reminders, backups, language/localization support.
4. **Consent & Compliance** – template agreements, data retention policy, anonymization workflow.
5. **Incentive Fulfillment** – payment processor, W-9 or tax forms, fulfillment SLA, audit log.

## Templates
- Recruiting tracker with status, notes, and consent links.
- Email sequences for invite, confirmation, reminder, thank-you.
- Incentive fulfillment checklist + finance handoff doc.

## Tips
- Keep participant PII in a restricted workspace; expose IDs/tags externally.
- Track over-contact frequency to avoid panel fatigue.
- Pair with `orchestrate-qualitative-lab` and `launch-quantitative-survey` for hands-free logistics.

---

## 输入

- 业务目标描述与相关结构化数据上下文。


## 输出

- 结构化分析结果、边界说明与可执行行动建议。
