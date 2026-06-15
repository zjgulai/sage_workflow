---
name: scm-supplier-evaluation
description: |
  Evaluate and score suppliers based on quality, cost, delivery, and service criteria.
  Use when user mentions "supplier assessment", "vendor evaluation", "supplier scoring",
  "factory audit", or requests help with selecting and managing suppliers.
version: "1.0.0"
complexity: "standard"
compatibility:
  claude: { status: "native" }
  kimi: { status: "native" }
  cursor: { status: "native" }
  gpt: { status: "bridge" }
  minimax: { status: "bridge" }
---

# Supplier Evaluation

Assess suppliers across multiple dimensions to make informed sourcing decisions.

## 适用场景

- 新供应商准入评估
- 季度供应商绩效考核
- 供应商对比选择
- 风险供应商识别
- 供应链优化

## 使用方法

1. 收集供应商信息
2. 定义评估维度
3. 获取评估报告

## 输入

- 供应商基本信息
- 历史交易数据
- 质量记录
- 交期表现
- 成本结构

## 输出

- 供应商评分卡
- 多维度对比
- 风险评估
- 合作建议
- 改进计划

## 示例

### 输入
```
供应商: 工厂A, 工厂B
评估维度: 质量, 价格, 交期, 服务
```

### 输出
```
## 供应商评估报告

### 综合评分
| 供应商 | 质量 | 价格 | 交期 | 服务 | 总分 |
|-------|-----|-----|-----|-----|-----|
| 工厂A | 9 | 7 | 8 | 8 | 8.0 |
| 工厂B | 7 | 9 | 6 | 7 | 7.3 |

### 建议
- 工厂A: 主要供应商（质量稳定）
- 工厂B: 备选供应商（价格优势）

### 风险
⚠️ 工厂B交期波动较大，需关注
```

## 注意事项

- 定期复评
- 多维度平衡
- 实地考察配合

## 相关Skills

- [scm-inventory-forecast-expert](./scm-inventory-forecast-expert) - 需求预测
- [pp-product-research-matrix](./pp-product-research-matrix) - 选品协作

## When Not to Use

- 纯物流商评估
- 单次交易决策
