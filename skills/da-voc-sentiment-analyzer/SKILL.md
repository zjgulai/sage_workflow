---
name: da-voc-sentiment-analyzer
description: |
  Analyze customer reviews to extract pain points, sentiment patterns, and actionable insights.
  Use when user mentions "review analysis", "customer feedback", "pain point extraction",
  "sentiment analysis", "VOC", or requests help with understanding customer opinions from reviews.
  中文触发：评论情感分析、批量评论分析、差评分析、痛点提取、词频统计、高频词、
  客户反馈分析、VOC 分析、评论 CSV、Amazon 评论批量分析、情感倾向统计、
  高频诉求、情绪倾向、诉求分析、评论洞察报告、用户评论分析。
  不适用：单帖/单页深挖（→ voc-single-post-intelligence-mining）、跨平台 VoC 重建
  （→ cbec-customer-voice-analyzer）、长期舆情监控（→ da-social-sentiment-tracker）。
version: "1.1.2"
complexity: "standard"
compatibility:
  claude: { status: "native" }
  kimi: { status: "native" }
  cursor: { status: "native" }
  gpt: { status: "bridge" }
  minimax: { status: "bridge" }
triggers:
  keywords:
    - "批量评论"
    - "Amazon 评论"
    - "评价情感"
    - "功能需求"
    - "行动优先级"
  phrases:
    - "评论痛点与卖点"
    - "aspect-based sentiment"
    - "top complaints"
  contexts:
    - "单平台产品评价的批量分析"
    - "评论数据中的投诉、优点与功能需求"
when_not_to_use:
  - "跨平台决策旅程"
  - "犹豫和迁移"
  - "单帖及评论串"
  - "长期社媒舆情监控"
input_schema:
  $schema: "https://json-schema.org/draft/2020-12/schema"
  type: object
  additionalProperties: false
  required: [reviews]
  properties:
    reviews:
      description: 规范化评价数组，或可由 parse_reviews 解析的 CSV/JSON 文本。
      oneOf:
        - type: string
          minLength: 1
        - type: array
          items:
            $ref: "#/$defs/review_record"
    aspect_keywords:
      type: object
      additionalProperties:
        type: array
        items: { type: string, minLength: 1 }
    top_n: { type: integer, minimum: 1 }
    min_reviews: { type: integer, minimum: 1 }
  $defs:
    review_record:
      type: object
      additionalProperties: true
      required: [text]
      properties:
        text: { type: string, minLength: 1 }
        rating: { type: number }
        date: { type: string }
        product_id: { type: string }
output_schema:
  $schema: "https://json-schema.org/draft/2020-12/schema"
  type: object
  additionalProperties: false
  required:
    - metadata
    - data_quality
    - sample_check
    - sentiment_distribution
    - aspect_analysis
    - pain_points_and_praise
    - priority_matrix
    - action_plan
    - report_text
  properties:
    metadata: { type: object }
    data_quality: { type: object }
    sample_check: { type: object }
    sentiment_distribution: { type: object }
    aspect_analysis: { type: object }
    pain_points_and_praise: { type: object }
    priority_matrix: { type: array, items: { type: object } }
    action_plan: { type: array, items: { type: object } }
    report_text: { type: string }
runtime:
  allowed_tools: []
  risk_level: low
  side_effects: [none]
  approval_required: false
  network_access: denied
---

# VOC Sentiment Analyzer

Analyze Voice of Customer from product reviews to identify pain points, feature requests, and sentiment trends.

## Review Intelligence Mode

When the task involves large volumes of product or business reviews, use review intelligence mode instead of a shallow sentiment summary.

This mode must produce:

- Sentiment overview: positive / neutral / negative distribution, trend, and emotional intensity.
- Aspect-based sentiment: sentiment by feature or theme, such as quality, shipping, battery, fit, comfort, app stability, support, or price.
- Top complaints and top praise: ranked by frequency and severity, with representative quotes.
- Feature requests: missing or desired capabilities separated from complaints.
- Priority matrix: `critical`, `important`, `nice_to_have`.
- Action plan: concrete recommendations with expected impact.

Do not keep source-specific tool constraints such as `AskUserQuestion`. If inputs are incomplete, ask concise clarification questions using the available interaction channel, or proceed with explicit assumptions and mark gaps.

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
- 高频负向评价和 top complaints
- top praise / pros / cons
- aspect-based sentiment
- feature requests
- priority matrix
- 改进建议清单
- 卖点提炼建议
- action plan with expected impact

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
- 不把所有评论平均处理；同时看 frequency、severity、recency 和 representative quote
- 评论采集和平台访问必须遵守公开或授权范围，不绕过登录、验证码或平台限制

## 相关Skills

- [so-amazon-listing-optimizer](./so-amazon-listing-optimizer) - 将VOC用于Listing优化
- [da-social-sentiment-tracker](./da-social-sentiment-tracker) - 站外舆情追踪
- [cbec-customer-voice-analyzer](./cbec-customer-voice-analyzer) - 跨平台决策旅程和竞品 VoC 矩阵

## When Not to Use

- 评价数量过少（<50条）
- 需要实时舆情监控（本Skill基于批量数据）
- 需要重建跨平台购买决策旅程（使用 cbec-customer-voice-analyzer）
