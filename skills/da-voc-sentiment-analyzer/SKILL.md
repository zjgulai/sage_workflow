---
name: da-voc-sentiment-analyzer
description: |
  Analyze customer reviews to extract pain points, sentiment patterns, and actionable insights.
  Use when user mentions "review analysis", "customer feedback", "pain point extraction",
  "sentiment analysis", "VOC", or requests help with understanding customer opinions from reviews.
version: "1.0.0"
complexity: "standard"
compatibility:
  claude: { status: "native" }
  kimi: { status: "native" }
  cursor: { status: "native" }
  gpt: { status: "bridge" }
  minimax: { status: "bridge" }
---

# VOC Sentiment Analyzer

Analyze Voice of Customer from product reviews to identify pain points, feature requests, and sentiment trends.

## 适用场景

- 评价数>100时的批量分析
- 差评原因聚类
- 卖点提炼
- 产品改进方向
- Listing优化依据

## 使用方法

1. 导出产品评价数据
2. 上传CSV或粘贴评价内容
3. 获取情感分析报告

## 输入

- 产品评价数据（CSV或文本）
- 分析维度要求
- 对比产品评价（可选）

## 输出

- 情感分布统计
- 痛点优先级排序
- 高频正向评价
- 改进建议清单
- 卖点提炼建议

## 示例

### 输入
```
评价数量: 500条
产品: 便携式蓝牙音箱
```

### 输出
```
## VOC分析报告

### 情感分布
- 正面: 65%
- 中性: 20%
- 负面: 15%

### Top5痛点
1. 续航时间不足 (32%提及)
2. 蓝牙连接不稳定 (18%)
3. 低音效果差 (15%)
4. 充电速度慢 (12%)
5. 防水等级不够 (8%)

### 卖点提炼
- "便携性好" (45%提及)
- "音质清晰" (38%)
- "外观时尚" (25%)

### 改进建议
针对续航痛点，下一代产品建议提升至30h+
```

## 注意事项

- 数据量越大分析越准确（建议>100条）
- 中英文评价需分开处理
- 注意时效性（新旧评价权重）

## 相关Skills

- [so-amazon-listing-optimizer](./so-amazon-listing-optimizer) - 将VOC用于Listing优化
- [da-social-sentiment-tracker](./da-social-sentiment-tracker) - 站外舆情追踪

## When Not to Use

- 评价数量过少（<50条）
- 需要实时舆情监控（本Skill基于批量数据）
