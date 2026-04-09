---
name: so-ecommerce-price-monitor
description: |
  Monitor and analyze pricing across multiple e-commerce platforms for competitive positioning.
  Use when user mentions "price monitoring", "competitive pricing", "price comparison",
  "dynamic pricing", or requests help with tracking prices across Amazon, Shopify, eBay, etc.
version: "1.0.0"
complexity: "minimal"
compatibility:
  claude: { status: "native" }
  kimi: { status: "native" }
  cursor: { status: "native" }
  gpt: { status: "bridge" }
  minimax: { status: "bridge" }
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
