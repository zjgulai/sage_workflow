---
name: so-ecommerce-price-monitor
description: |
  Monitor and analyze pricing across multiple e-commerce platforms for competitive positioning.
  Use when user mentions "price monitoring", "competitive pricing", "price comparison",
  "dynamic pricing", or requests help with tracking prices across Amazon, Shopify, eBay, etc.
  中文触发：多平台价格监控、价格对比、定价分析、价格波动、竞品价差、
  调价参考、跨平台价格追踪、动态定价。
  不适用：Amazon 竞品 ASIN 动态/促销/listing 监控（→ so-amazon-competitor-monitor）、
  预警+历史曲线+重定价数据（→ ecom-platform-price-monitor）。
version: "1.0.0"
complexity: "minimal"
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

# E-commerce Price Monitor

Simple and effective price monitoring across multiple e-commerce platforms.

## 适用场景

- 跨平台价格对比
- 竞品定价策略分析
- 价格调整决策支持
- 促销活动效果追踪

## 使用方法

1. 输入产品链接或ASIN
2. 指定监控平台
3. 获取价格分析报告

## 输入

- 产品标识（ASIN/SKU/链接）
- 目标平台列表
- 监控周期

## 输出

- 各平台价格对比表
- 价格趋势图
- 定价建议

## 示例

### 输入
```
产品: XYZ Bluetooth Speaker
平台: Amazon, eBay, Walmart
```

### 输出
```
## 价格监控报告

| 平台 | 当前价格 | 7天前 | 变化 |
|-----|---------|------|------|
| Amazon | $49.99 | $49.99 | - |
| eBay | $45.99 | $49.99 | -8% |
| Walmart | $47.99 | $52.99 | -9% |

## 建议
市场均价呈下降趋势，建议评估成本结构
```

## 相关Skills

- [so-amazon-competitor-monitor](./so-amazon-competitor-monitor) - Amazon专项监控

## When Not to Use

- 需要复杂的成本分析（使用claude-ecom）
