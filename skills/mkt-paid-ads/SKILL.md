---
name: mkt-paid-ads
description: |
  付费广告优化与策略制定。提供预算分配、出价策略、受众优化、投放分析。
  Use when user needs paid advertising optimization, budget allocation, bidding strategy, or campaign analysis.
  Use when user mentions "付费广告", "广告优化", "出价策略", "预算分配", "ROAS提升".
  Do NOT use for ad creative copywriting (use mkt-ad-creative) or organic social media content.
version: "1.0.0"
complexity: "standard"
compatibility:
  claude: { status: "native" }
  kimi: { status: "native" }
  cursor: { status: "native" }
  gpt: { status: "bridge" }
  minimax: { status: "bridge" }
parent_skill: marketingskills
related_skills:
  - mkt-ad-creative
  - mkt-cro-optimization
  - mkt-launch-strategy
ecommerce_domain:
  - 品牌营销
  - GTM市场推广
business_scenarios:
  - 广告账户优化
  - 预算重新分配
  - 受众定向调整
  - 投放数据分析
input_requirements:
  - 历史投放数据
  - 当前预算与ROAS
  - 目标受众信息
  - 竞品投放情况
output_deliverables:
  - 预算分配建议
  - 出价策略方案
  - 受众优化建议
  - 投放数据分析报告
---

## 核心功能

### 预算分配策略
- 多渠道预算分配模型
- 季节性预算调整
- 新产品/成熟产品差异化预算

### 出价策略优化
- CPC/CPM/CPA出价建议
- 自动出价 vs 手动出价
- 分时段出价调整

### 受众定向优化
- 受众分层策略
- Lookalike受众扩展
- 再营销受众设置

### 投放数据分析
- 关键指标解读（ROAS、CPA、CTR）
- 数据异常诊断
- 优化建议优先级

## When to Use

- Optimize advertising budget allocation across channels
- Develop bidding strategies for paid campaigns
- Refine audience targeting for better ROAS
- Analyze paid campaign performance data

## When Not to Use

- Do NOT use for ad creative copywriting (use mkt-ad-creative instead)
- Do NOT use for organic social media content
- Do NOT use for landing page optimization (use mkt-cro-optimization instead)
- Do NOT use for email marketing

## Usage

```
# Budget optimization
Provide historical data + total budget + target ROAS

# Audience optimization
Provide existing audience data + conversion data

# Bidding strategy
Provide platform + competitive environment + target cost
```

## 输出示例

**预算分配建议**:
- Facebook: 40%（成熟渠道，稳定ROAS）
- Google: 35%（高意图流量）
- TikTok: 25%（测试新渠道）

## 注意事项

1. **数据依赖**: 需要足够的历史数据支撑建议
2. **平台差异**: 不同平台算法和最佳实践不同
3. **持续优化**: 建议每周回顾数据并调整
