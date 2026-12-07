---
name: crisis-playbooks
description: Use when incidents occur and you need pre-approved workflows, templates, and escalation paths.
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
title: 危机公关手册
triggers:
- 危机公关手册
- pr
---

# Crisis Communications Playbooks Skill

## When to Use
- Service outages, security incidents, compliance/regulatory events.
- Negative press cycles or social media escalations.
- Sensitive executive/HR news requiring coordinated messaging.

## Framework
1. **Severity Matrix** – classify incidents (P1-P4) with response SLAs and approvers.
2. **Escalation Tree** – who to notify, in what order, via which channels.
3. **Message Kits** – holding statements, customer/partner/internal scripts, social/status updates.
4. **Channel Sequence** – timeline for status page, email, press, social, internal posts.
5. **Monitoring & Recovery** – tracking sentiment, rumor control, follow-up updates.

## Templates
- Incident briefing doc (facts, unknowns, owners, deadlines).
- Approval checklist for legal/security/executive signoff.
- Post-incident report with RCA, comms metrics, and improvement actions.

## Tips
- Rehearse quarterly with tabletop exercises.
- Keep localized versions for regulated markets.
- Archive every incident’s comms artifacts for compliance and learning.

---

## 输入

- 业务目标描述与相关结构化数据上下文。


## 输出

- 结构化分析结果、边界说明与可执行行动建议。
