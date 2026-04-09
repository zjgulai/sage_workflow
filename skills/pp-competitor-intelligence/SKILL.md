---
name: pp-competitor-intelligence
description: |
  Gather and analyze competitive intelligence from multiple sources.
  Use when user mentions "competitor analysis", "competitive research", "market intelligence",
  "competitor strategy", or requests help with understanding competitor positioning and tactics.
version: "1.0.0"
complexity: "standard"
compatibility:
  claude: { status: "native" }
  kimi: { status: "native" }
  cursor: { status: "native" }
  gpt: { status: "bridge" }
  minimax: { status: "bridge" }
---

# Competitor Intelligence

Comprehensive competitor research and analysis to inform strategic decisions.

## 适用场景

- 竞品档案建立
- 竞争策略分析
- 定价策略制定
- 差异化定位
- 市场进入决策

## 使用方法

1. 确定主要竞品
2. 收集竞品信息
3. 获取情报分析报告

## 输入

- 竞品列表
- 情报来源（网站/报告/评价）
- 分析维度要求
- 自身产品对比基准

## 输出

- 竞品档案卡片
- 能力对比矩阵
- 策略洞察
- 威胁评估
- 应对建议

## 示例

### 输入
```
竞品: BrandA, BrandB, BrandC
分析维度: 产品特性, 价格, 渠道, 营销
```

### 输出
```
## 竞品情报报告

### BrandA
- 定位: 高端市场
- 价格: $79.99 (溢价30%)
- 渠道: 直营+亚马逊
- 优势: 品牌知名度高
- 弱点: 产品创新慢

### 竞争格局
- 价格带分布: [图示]
- 功能对比: [矩阵]
- 份额估算: BrandA 25%, BrandB 18%

### 建议
差异化机会: 中端市场+创新功能
```

## 注意事项

- 遵守竞争情报伦理
- 仅使用公开信息
- 注意信息时效性

## 相关Skills

- [so-amazon-competitor-monitor](./so-amazon-competitor-monitor) - Amazon专项监控
- [pp-product-research-matrix](./pp-product-research-matrix) - 选品决策

## When Not to Use

- 需要实时价格监控（使用ecommerce-price-monitor）
- 非法情报获取
