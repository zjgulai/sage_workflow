---
name: media-database
description: Use when researching, segmenting, and maintaining journalist/analyst contact lists.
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
title: 媒体资料库
triggers:
- 媒体资料库
- pr
---

# Media Database Operations Skill

## When to Use
- Building pitch lists for launches or thought-leadership campaigns.
- Cleaning and deduping media contacts after staffing changes.
- Tracking interactions, responses, and embargo agreements.

## Framework
1. **Research** – pull inputs from tools (MuckRack, Propel, manual research) covering recent articles, beats, social handles.
2. **Segmentation** – categorize by beat, outlet tier, region, relationship status, preferred format.
3. **Compliance** – store consent notes, GDPR considerations, embargo agreements, NDAs.
4. **Maintenance** – monthly hygiene (bounces, role changes, new publications).
5. **Insights** – log interactions to inform future pitches and avoid over-contacting.

## Templates
- Media list CSV schema.
- Outreach CRM board (status, last touch, next step).
- Consent/embargo tracking sheet.

## Tips
- Keep tags consistent so filters work across launches.
- Track social handles for quick DM coordination during crises.
- Note journalist preferences (format, lead time, exclusives) to personalize outreach.

---

## 输入

- 业务目标描述与相关结构化数据上下文。


## 输出

- 结构化分析结果、边界说明与可执行行动建议。
