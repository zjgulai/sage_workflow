---
name: partner-revenue-desk
description: Operating model for tracking, attributing, and accelerating partner-sourced revenue。触发词：partner revenue desk。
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
title: 伙伴营收台
triggers:
- 伙伴营收台
- content-gtm
---

# Partner Revenue Desk Skill

## When to Use
- Forecasting partner-sourced/ influenced revenue for leadership updates.
- Monitoring incentives, SPIFs, and MDF utilization tied to partner pipeline.
- Coordinating RevOps, finance, and partner teams on attribution disputes.

## Framework
1. **Revenue Taxonomy** – sourced vs influenced vs co-sell, stage definitions, SLAs.
2. **Process Flow** – intake → validation → attribution → approval → reporting.
3. **Data Stack** – CRM objects, PRM integrations, BI dashboards, alerting.
4. **Incentive Hooks** – payout rules, MDF governance, exception workflows.
5. **Escalation Paths** – playbooks for disputes, double counting, or compliance risks.

## Templates
- Revenue desk runbook with RACI + cadence.
- Attribution audit checklist.
- MDF utilization tracker with projected ROI.

## Tips
- Align definitions with finance early; lock requirements before launching SPIFs.
- Automate alerts for stalled partner deals to keep velocity high.
- Pair with `build-co-sell-playbook` and `run-partner-qbr` for closed-loop reporting.

---

## 输入

- 业务目标描述与相关结构化数据上下文。


## 输出

- 结构化分析结果、边界说明与可执行行动建议。
