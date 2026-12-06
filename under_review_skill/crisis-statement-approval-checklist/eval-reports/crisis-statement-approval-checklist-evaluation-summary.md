---
title: Crisis Statement Approval Checklist Evaluation Summary
doc_type: analysis
module: skill-lifecycle
topic: crisis-statement-approval-checklist-evaluation
status: draft
created: 2026-12-06
updated: 2026-12-06
owner: self
source: human+ai
---

# Crisis Statement Approval Checklist Evaluation Summary

## Result

- Static content score: 91/100。
- Threshold: 85/100。
- Static content gate: pass。
- Structural validator: pass。
- Promotion decision: not promoted。

## Evidence

- `validate-skill.py --strict`：score=100，errors=0，warnings=0。
- 本评估是 L1 static manual review。
- 0.1.2 静态复核沿用 91/100 的保守评分。
- v2 A+B solver 已执行。
- v2 approval 正例和 hard-negative 正式 judge 已执行。
- 两个场景三臂均为 9/9，均为 ceiling case。

## Main residual risks

1. `examples/evals.json` 尚未执行。
2. v1 hard-negative 含显式泄漏，不能作为独立边界证据。
3. approval 正例 candidate 在 v2 为 9/9，但对照臂也为 9/9，独立收益仍未证明。
4. 当前题目族覆盖不足。
5. 静态内容评分不构成行为质量证据。
