---
name: insights-repository-kit
description: Governance + tooling pattern for storing research artifacts, tagging, and discovery。触发词：insights repository kit。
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
title: 洞察库治理
triggers:
- 洞察库治理
- research-selection
---

# Insights Repository Kit Skill

## When to Use
- Archiving research deliverables, raw data, transcripts, and notes.
- Enabling self-serve discovery of past research to prevent duplicate studies.
- Setting up governance for access control, tagging, and retention policies.

## Framework
1. **Structure** – libraries for briefs, raw data, synthesis, decision logs, assets.
2. **Metadata** – tags for persona, lifecycle, product area, method, confidence, expiry.
3. **Access & Permissions** – roles for contributors, reviewers, consumers, legal.
4. **Versioning** – changelog, superseded flags, linkage to experiments or roadmap items.
5. **Discovery** – search templates, digest generation, and notification hooks.

## Templates
- Repository IA diagram + folder/Notion/database schema.
- Metadata dictionary with tag definitions and required fields.
- Intake/update form for adding new studies with validation logic.

## Tips
- Automate ingestion from survey tools and recording platforms when possible.
- Require executive summaries + decisions so assets stay actionable.
- Pair with `run-market-landscape-study` and `orchestrate-qualitative-lab` to auto-file outputs.

---

## 输入

- 业务目标描述与相关结构化数据上下文。


## 输出

- 结构化分析结果、边界说明与可执行行动建议。
