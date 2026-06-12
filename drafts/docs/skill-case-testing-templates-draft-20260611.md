---
title: Skill 案例测试与成功案例模板
doc_type: workflow
module: skills-governance
topic: skill-case-testing-templates
status: draft
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# Skill 案例测试与成功案例模板

## 1. 使用边界

本模板用于 `skills/{skill-name}/tests/` 和 `skills/{skill-name}/examples/` 的案例测试、优化记录和成功案例沉淀。

不要把调试过程复制进 `examples/`。`tests/` 保存过程证据，`examples/` 只保存可复用成功案例。

## 2. `tests/cases/{case-slug}/scenario-input.md`

```md
---
title: {Skill Name} 测试输入：{Case Title}
doc_type: other
module: {skill-name}
topic: test-input-{case-slug}
status: stable
created: YYYY-MM-DD
updated: YYYY-MM-DD
owner: self
source: human+ai
---

# {Skill Name} 测试输入：{Case Title}

## Case Metadata

- Skill Under Test:
- Case Slug:
- Data Source: Virtual Fixture | Sanitized Real Case | Public Source | Repo Internal Case
- Fixture Version:
- Business Goal:
- Expected Output:

## Input Payload

## Constraints

## Success Criteria
```

## 3. `tests/cases/{case-slug}/scenario-output.md`

```md
---
title: {Skill Name} 测试输出：{Case Title}
doc_type: other
module: {skill-name}
topic: test-output-{case-slug}
status: stable
created: YYYY-MM-DD
updated: YYYY-MM-DD
owner: self
source: human+ai
---

# {Skill Name} 测试输出：{Case Title}

## Verdict

- Result: pass | fail | partial
- Confidence: high | medium | low
- Rationale:

## Output

## Evidence Trace

## Assumptions

## Missing Inputs

## Follow-up Actions
```

## 4. `tests/cases/{case-slug}/acceptance-checklist.md`

```md
---
title: {Skill Name} 验收清单：{Case Title}
doc_type: other
module: {skill-name}
topic: acceptance-{case-slug}
status: stable
created: YYYY-MM-DD
updated: YYYY-MM-DD
owner: self
source: human+ai
---

# {Skill Name} 验收清单：{Case Title}

- [ ] 触发条件准确。
- [ ] 输入缺口被明确标注。
- [ ] 输出符合 Skill 职责边界。
- [ ] 关键结论可追溯到输入证据。
- [ ] 没有编造外部数据。
- [ ] 行动建议可执行。
- [ ] 残余风险已说明。
- [ ] 成功案例可复用。
```

## 5. `tests/cases/{case-slug}/validation.json`

```json
{
  "skill": "{skill-name}",
  "case_slug": "{case-slug}",
  "result": "pass",
  "confidence": "high",
  "data_source": "Virtual Fixture",
  "checks": {
    "trigger_accuracy": "pass",
    "input_completeness": "pass",
    "output_boundary": "pass",
    "evidence_traceability": "pass",
    "no_fabrication": "pass",
    "actionability": "pass",
    "residual_risk": "pass"
  },
  "optimization_required": false,
  "success_case_path": "examples/{skill-name}-success-case-{case-slug}-stable.md"
}
```

## 6. `tests/cases/{case-slug}/optimization-notes.md`

```md
---
title: {Skill Name} 优化记录：{Case Title}
doc_type: other
module: {skill-name}
topic: optimization-{case-slug}
status: stable
created: YYYY-MM-DD
updated: YYYY-MM-DD
owner: self
source: human+ai
---

# {Skill Name} 优化记录：{Case Title}

## Baseline Finding

## Change Applied

## Retest Result

## No Change Rationale

## Remaining Risk
```

## 7. `examples/{skill-name}-success-case-{case-slug}-stable.md`

```md
---
title: {Skill Name} 成功案例：{Case Title}
doc_type: other
module: {skill-name}
topic: success-case-{case-slug}
status: stable
created: YYYY-MM-DD
updated: YYYY-MM-DD
owner: self
source: human+ai
---

# {Skill Name} 成功案例：{Case Title}

## Case Context

- Skill Under Test:
- Data Source:
- Case Date:
- Business Goal:

## Input

## Output Summary

## Why This Passed

## Optimization Applied

## Residual Risk

## Reuse Guidance
```

## 8. 晋升规则

模板经 Batch 0 三个试点验证后，再迁入 `docs/workflows/` 形成正式工作流文档。
