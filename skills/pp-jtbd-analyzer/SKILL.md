---
name: pp-jtbd-analyzer
description: |
  Apply Jobs-to-be-Done framework to uncover customer needs and product opportunities.
  Use when user mentions "customer needs", "job to be done", "user research",
  "demand analysis", "pain points", or requests help with understanding why customers buy products.
version: "1.0.0"
complexity: "complex"
compatibility:
  claude: { status: "native" }
  kimi: { status: "native" }
  cursor: { status: "native" }
  gpt: { status: "bridge" }
  minimax: { status: "bridge" }
---

# JTBD Analyzer

Apply Jobs-to-be-Done framework to analyze customer needs, uncover purchase motivations, and identify product opportunities.

## 适用场景

- 用户需求深度分析
- 购买动机研究
- 产品功能优先级
- 差异化定位
- 新品概念验证

## 使用方法

1. 输入产品类别和目标用户
2. 提供评价/访谈/调研数据
3. 获取JTBD分析报告

## 输入

- 产品类别
- 用户评价数据
- 用户访谈记录（可选）
- 竞品对比数据

## 输出

- 用户任务清单（Jobs）
- 痛点与收益分析
- 情境触发因素
- 竞争替代方案
- 产品机会点

## 示例

### 输入
```
产品: 便携式蓝牙音箱
数据来源: 1000条用户评价
```

### 输出
```
## JTBD分析报告

### 核心任务 (Jobs)
1. 在户外活动中享受音乐
2. 旅途中轻便携带音响
3. 聚会时分享音乐
4. 运动时获得节奏激励

### 痛点分析
- 功能型: 续航不足、连接不稳定
- 情感型: 担心音质不够好、怕打扰他人
- 社会型: 想在朋友面前展示品味

### 产品机会
1. 超长续航版本 (针对户外场景)
2. 双音箱互联功能 (针对聚会场景)
3. 运动专用便携设计
```

## 注意事项

- 需真实用户数据支撑
- JTBD侧重"为什么"而非"是什么"
- 结合定量和定性分析

## 相关Skills

- [da-voc-sentiment-analyzer](./da-voc-sentiment-analyzer) - 评价数据源
- [pp-product-research-matrix](./pp-product-research-matrix) - 选品方向
- [so-amazon-listing-optimizer](./so-amazon-listing-optimizer) - 卖点提炼

## When Not to Use

- 纯数据趋势分析（使用claude-ecom）
- 需要快速答案时（JTBD需要深度分析）
