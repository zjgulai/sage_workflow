---
name: so-amazon-competitor-monitor
description: |
  Monitor Amazon competitor activities including price changes, promotions, and listing updates.
  Use when user mentions "competitor tracking", "price monitoring", "ASIN analysis",
  "competitive intelligence", or requests help with monitoring rival sellers on Amazon.
  中文触发：竞品监控、ASIN 监控、对手动态跟踪、价格/促销/listing 改动监控、
  竞品异动提醒、Best Sellers 变动、竞品广告变化、卖家动态追踪。
  不适用：多平台价格监控与定价分析（→ so-ecommerce-price-monitor / ecom-platform-price-monitor）、
  竞品战略分析（→ pp-competitor-intelligence）。
version: "1.0.0"
complexity: "standard"
compatibility:
  claude: { status: "native" }
  kimi: { status: "native" }
  cursor: { status: "native" }
  gpt: { status: "bridge" }
  minimax: { status: "bridge" }
input_schema:
  $schema: https://json-schema.org/draft/2020-12/schema
  type: object
  additionalProperties: true
  properties:
    params:
      type: object
      additionalProperties: true
  required:
  - params
output_schema:
  $schema: https://json-schema.org/draft/2020-12/schema
  type: object
  additionalProperties: true
  description: Typed object envelope returned by the canonical core.py/run.py entrypoint; field-level refinements may narrow this baseline.
  properties:
    result: {}
    report_text:
      type: string
    output_file:
      type: string
runtime:
  allowed_tools:
  - filesystem.read
  - filesystem.write
  risk_level: low
  side_effects:
  - local_file_write
  approval_required: true
  network_access: denied
---

# Amazon Competitor Monitor

Track and analyze competitor activities on Amazon to stay competitive and respond quickly to market changes.

## 适用场景

- 日常竞品价格监控
- 竞品促销活动跟踪
- 竞品Listing变更监测
- 新品上架竞争分析
- Buy Box变化追踪

## 使用方法

1. 输入目标竞品ASIN列表
2. 设置监控维度（价格、排名、评价等）
3. 获取竞品分析报告
4. 配置定期监控（可选）

## 输入

- 竞品ASIN列表
- 监控频率要求
- 关注的维度（价格/评价/排名/促销）
- 历史数据（如有）

## 输出

- 竞品价格变动报告
- 促销活动汇总
- 评价变化趋势
- 排名波动分析
- 应对建议

## 示例

### 输入
```
竞品ASIN: B08N5WRWNW, B08N5M7S6K
我的ASIN: B08XXXXX
监控维度: 价格, 评价数, 星级
```

### 输出
```
## 竞品监控报告

### ASIN: B08N5WRWNW
- 价格: $29.99 → $24.99 (降价16%)
- 评价: 1,234 → 1,289 (+55)
- 星级: 4.3 → 4.2
- 动作: 启动Lightning Deal

### 建议
1. 评估是否跟进降价
2. 检查库存水位应对可能的需求增长
3. 考虑启动促销活动
```

## 注意事项

- 遵守Amazon服务条款
- 避免过度频繁的自动化抓取
- 关注归因（竞品降价可能引发连锁反应）

## 相关Skills

- [so-ecommerce-price-monitor](./so-ecommerce-price-monitor) - 跨平台价格监控
- [pp-competitor-intelligence](./pp-competitor-intelligence) - 深度竞品情报分析

## When Not to Use

- 非Amazon平台的竞品监控
- 需要实时自动化监控（本Skill基于提供的数据分析）
