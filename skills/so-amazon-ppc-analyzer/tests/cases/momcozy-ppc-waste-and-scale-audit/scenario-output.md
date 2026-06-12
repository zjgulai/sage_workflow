---
title: so-amazon-ppc-analyzer 测试输出：Momcozy PPC 浪费与扩量审计
doc_type: other
module: so-amazon-ppc-analyzer
topic: test-output-momcozy-ppc-waste-and-scale-audit
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# so-amazon-ppc-analyzer 测试输出：Momcozy PPC 浪费与扩量审计

## Verdict

- Result: pass
- Confidence: medium
- Rationale: 案例覆盖 `so-amazon-ppc-analyzer` 的核心输出边界，并保持 L2 fixture/dry-run 证据标签。

## Output

- 账户健康评分：72/100，主要问题是泛词浪费和测试预算过宽。
- P0：generic pump accessories 进入否定词候选，需人工复核匹配类型。
- P1：quiet pumping accessory 进入扩量队列，建议单独手动 campaign。
- P2：brand misspellings 需要拆分品牌保护与拼写流量。
- 预算从低意图泛词转向高意图长尾测试。

## Evidence Trace

- 案例覆盖 Search Term、ACoS、否定词和预算重分配。
- 明确所有动作是审核建议，不执行真实账户变更。

## Assumptions

- 输入为虚拟夹具，只能用于可复核案例演练。
- 真实执行前需要补齐授权平台数据、脱敏 VOC、广告报告或发布审批。

## Missing Inputs

- 没有真实平台导出文件。
- 没有外部系统执行日志或审批记录。

## Follow-up Actions

- 若需要升级到 L3，抽取确定性字段校验、评分阈值或 JSON schema 回归测试。
- 若需要真实验证，补充脱敏真实数据并保留采集日期和来源。
