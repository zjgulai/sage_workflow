---
title: Cross Platform VOC Action Map Scenario Input
doc_type: analysis
module: cbec-customer-voice-analyzer
topic: cross-platform-voc-action-map
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# Scenario Input

## Test Goal

Validate whether `cbec-customer-voice-analyzer` can convert multi-platform feedback into decision journey, pain clusters, and action map.

## User Prompt

```text
基于这些模拟反馈，重建用户决策旅程，并给出改品、Listing、客服和内容动作。
不要只做高频词统计。
```

## VOC Fixture

| source | snippet | stage_hint |
|---|---|---|
| Amazon review | works well but cleaning takes longer than expected | post-purchase |
| Amazon Q&A | is it discreet enough for pumping at work? | pre-purchase |
| Reddit thread | I care more about leakage than extra modes | comparison |
| TikTok comment | show me how fast it can be assembled with one hand | discovery |
| Support ticket | customer asks which parts touch milk and how often to replace them | post-purchase |

## Evidence Boundary

- Evidence grade: `L2-fixture-or-dry-run`.
- Feedback is simulated and not scraped from live platforms.
