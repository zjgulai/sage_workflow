---
title: mkt-social-content 测试输出：Momcozy 社媒内容日历
doc_type: other
module: mkt-social-content
topic: test-output-momcozy-social-content-calendar-drill
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# mkt-social-content 测试输出：Momcozy 社媒内容日历

## Verdict

- Result: pass
- Confidence: medium
- Rationale: 案例覆盖 `mkt-social-content` 的核心输出边界，并保持 L2 fixture/dry-run 证据标签。

## Output

- 14 天内容日历按教育、场景、FAQ、UGC prompt 和产品使用步骤分组。
- TikTok 脚本使用 0-3s hook、3-20s routine demo、20-30s soft CTA。
- Instagram caption 更偏视觉和保存价值，Facebook group post 更偏讨论问题。
- Hashtag 以场景和护理 routine 为主，不堆砌无关热门标签。

## Evidence Trace

- 案例覆盖 organic social 的平台差异和内容节奏。
- 输出没有冒充真实发布、真实 UGC、达人合作或平台表现。

## Assumptions

- 输入为虚拟夹具，只能用于可复核案例演练。
- 真实执行前需要补齐授权平台数据、广告报告、邮件平台日志、CRM 同意记录、订单 CSV、CMS 发布记录、实验配置或业务审批。

## Missing Inputs

- 没有真实平台导出文件。
- 没有外部系统执行日志或审批记录。

## Follow-up Actions

- 若需要升级到 L3，抽取确定性字段校验、路由规则、计算公式或 JSON schema 回归测试。
- 若需要真实验证，补充脱敏真实数据并保留采集日期、来源和授权边界。
