---
name: scm-inventory-forecast-expert
description: |
  Forecast inventory needs based on sales trends, seasonality, and lead times.
  Use when user mentions "inventory forecast", "stock planning", "replenishment",
  "demand planning", or requests help with predicting inventory requirements and avoiding stockouts.
version: "1.0.0"
complexity: "standard"
compatibility:
  claude: { status: "native" }
  kimi: { status: "native" }
  cursor: { status: "native" }
  gpt: { status: "bridge" }
  minimax: { status: "bridge" }
---

# Inventory Forecast Expert

Predict inventory requirements based on historical sales data, seasonality patterns, and lead times.

## 适用场景

- 备货规划
- 库存预警
- 补货建议
- 季节性预测
- 安全库存计算

## 使用方法

1. 提供历史销售数据
2. 指定预测周期
3. 获取补货计划

## 输入

- 历史销售数据CSV
- 预测周期
- 供应商交期
- 安全库存天数
- 促销计划（可选）

## 输出

- 需求预测报告
- 补货建议清单
- 库存水位预警
- 资金占用预估
- 优化建议

## 示例

### 输入
```
历史数据: 12个月销售记录
预测周期: 3个月
交期: 45天
安全库存: 30天
```

### 输出
```
## 库存预测报告

### 3个月需求预测
- 产品A: 1,200件
- 产品B: 800件
- 产品C: 2,000件

### 补货建议
| SKU | 当前库存 | 建议补货量 | 建议下单日 |
|-----|---------|-----------|-----------|
| A | 300 | 1,500 | 立即 |
| B | 450 | 600 | 2周后 |
| C | 800 | 1,800 | 立即 |

### 风险提示
⚠️ 产品A: 预计2周后断货
```

## 注意事项

- 数据质量影响预测准确性
- 考虑促销和季节性因素
- 定期更新预测模型

## 相关Skills

- [da-ecom-insights](./da-ecom-insights) - 销售数据分析
- [scm-supplier-evaluation](./scm-supplier-evaluation) - 供应能力评估

## When Not to Use

- 纯物流追踪（使用logistics-tracker）
- 无历史数据的新品
