---
name: da-ecom-insights
description: |
  Comprehensive e-commerce data analysis and business review from order/sales CSV.
  Use when user mentions "sales review", "business report", "GMV analysis",
  "weekly report", "KPI breakdown", or requests help with e-commerce performance analysis.
version: "1.0.0"
complexity: "complex"
compatibility:
  claude: { status: "native" }
  kimi: { status: "native" }
  cursor: { status: "native" }
  gpt: { status: "bridge" }
  minimax: { status: "bridge" }
---

# E-Commerce Insights

Generate comprehensive business review reports from order/sales CSV data.

## 适用场景

- 周/月度销售复盘
- GMV-转化率-AOV趋势分析
- KPI分解与归因
- 新客vs回购客分析
- 业绩诊断与行动建议

## 使用方法

1. 导出订单/销售CSV
2. 上传数据文件
3. 指定分析周期（30d/90d/365d）
4. 获取完整复盘报告

## 输入

- 订单CSV文件
- 分析周期
- 目标KPI基准
- 历史对比数据（可选）

## 输出

- REVIEW.md完整报告
- KPI分解树
- 红绿信号标注
- 归因分析
- 行动建议清单

## 示例

### 输入
```
CSV文件: orders_2026_q1.csv
分析周期: 90天
目标ACoS: 25%
```

### 输出
```
## 90天业务复盘报告

### 核心指标
- GMV: $1.2M (↑15% vs 上季)
- 转化率: 12.3% (↓0.5% vs 目标)
- AOV: $45.6 (↑8%)

### 诊断发现
🔴 转化率低于目标：主因移动端体验问题
🟢 AOV提升：捆绑销售策略奏效

### 行动建议
1. 优化移动端结账流程
2. 扩大高转化产品库存
3. 调整广告预算分配
```

## 注意事项

- 支持Amazon/Shopify/独立站数据格式
- 数据脱敏后再上传
- 大文件建议分批次分析

## 相关Skills

- [scm-inventory-forecast-expert](./scm-inventory-forecast-expert) - 基于销售预测库存
- [so-amazon-ppc-analyzer](./so-amazon-ppc-analyzer) - 广告表现分析
- [da-voc-sentiment-analyzer](./da-voc-sentiment-analyzer) - 用户评价分析

## When Not to Use

- 实时数据分析（本Skill基于批量CSV）
- 非电商业务数据
