---
name: so-amazon-ppc-analyzer
description: |
  Analyze and optimize Amazon PPC advertising campaigns for better ROAS and lower ACoS.
  Use when user mentions "PPC analysis", "advertising optimization", "ROAS improvement",
  "ACoS too high", "sponsored products", or requests help with Amazon ad campaign analysis.
version: "1.0.0"
complexity: "standard"
compatibility:
  claude: { status: "native" }
  kimi: { status: "native" }
  cursor: { status: "native" }
  gpt: { status: "bridge" }
  minimax: { status: "bridge" }
---

# Amazon PPC Analyzer

Analyze Amazon PPC campaigns to identify waste, optimize bids, and improve advertising performance.

## 适用场景

- ACoS高于目标值时的诊断优化
- 搜索词报告分析
- 自动竞价策略制定
- 广告活动结构优化
- 预算分配建议

## 使用方法

1. 导出Amazon广告搜索词报告
2. 上传CSV文件或提供数据
3. 获取分析报告和优化建议
4. 执行建议操作（可选，建议人工审核后执行）

## 输入

- 搜索词报告CSV（Search Term Report）
- 广告活动报告
- 目标ACoS
- 当前预算限制

## 输出

- 浪费花费识别报告
- 高绩效关键词清单
- 否定关键词建议
- 竞价调整建议
- 预算重分配方案
- 优化后预期效果

## 示例

### 输入
```
目标ACoS: 25%
当前ACoS: 35%
搜索词报告: [CSV数据]
```

### 输出
```
## 浪费花费分析
- 识别出 $4,300 无转化花费
- 12个关键词建议加入否定词

## 优化建议
1. 暂停低效广告活动: Campaign-XYZ
2. 降低竞价: keyword-abc (当前$2.5 → 建议$1.8)
3. 增加预算: 高转化活动 Campaign-ABC
4. 新增否定词: [list of keywords]

## 预期效果
优化后预计ACoS降至 22%
```

## 注意事项

- 所有操作建议人工审核后再执行
- 设置竞价上限防止失控
- 关注归因周期（7天/14天）
- 区分自动和手动广告策略

## 相关Skills

- [da-ecom-insights](./da-ecom-insights) - 整体销售数据分析
- [so-amazon-listing-optimizer](./so-amazon-listing-optimizer) - Listing质量影响广告表现

## When Not to Use

- 非Amazon广告平台（如Google Ads, Meta Ads）
- 需要AI直接自动调整竞价时（本Skill仅提供分析建议）
