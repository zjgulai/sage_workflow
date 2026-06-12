---
title: ecom-platform-price-monitor 测试输出：Momcozy 平台价格风险预警演练
doc_type: other
module: ecom-platform-price-monitor
topic: test-output-momcozy-platform-price-risk-alert
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# ecom-platform-price-monitor 测试输出：Momcozy 平台价格风险预警演练

## Verdict

- Result: pass
- Confidence: medium
- Rationale: 案例覆盖 `ecom-platform-price-monitor` 的核心输出边界，并保持 L2 fixture/dry-run 证据标签。

## Output

- eBay 价格低于 MAP floor 且周降幅超过阈值，标记 P0。
- Amazon 周降幅约 7%，未超过阈值但进入 watch。
- AliExpress 价格明显偏低，需核实是否同款、仿品或非授权渠道。
- 重定价建议保持人工复核，先确认来源可信度和授权状态。

## Evidence Trace

- 案例覆盖多平台价格、阈值、MAP 风险和来源标签。
- 该 Skill 已有 provider logging Python 测试；本案例只补业务夹具，不声明真实价格监控运行。

## Assumptions

- 输入为虚拟夹具，只能用于可复核案例演练。
- 真实执行前需要补齐授权平台数据、订单 CSV、价格 API 日志、Sorftime 导出、社媒监听导出、竞品截图、PIM/CMS 发布记录或业务审批。

## Missing Inputs

- 没有真实平台导出文件。
- 没有外部系统执行日志或审批记录。

## Follow-up Actions

- 若需要升级到 L3，抽取确定性字段校验、计算公式、格式转换、provider fallback 或 JSON schema 回归测试。
- 若需要真实验证，补充脱敏真实数据并保留采集日期、来源和授权边界。
