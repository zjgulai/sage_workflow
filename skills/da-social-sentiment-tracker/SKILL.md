---
name: da-social-sentiment-tracker
description: |
  Track and analyze brand sentiment across social media platforms.
  Use when user mentions "social listening", "brand monitoring", "social sentiment",
  "reputation tracking", or requests help with monitoring brand perception on social media.
version: "1.0.2"
complexity: "standard"
compatibility:
  claude: { status: "native" }
  kimi: { status: "native" }
  cursor: { status: "native" }
  gpt: { status: "bridge" }
  minimax: { status: "bridge" }
triggers:
  keywords:
    - "品牌舆情"
    - "社媒舆情"
    - "声量趋势"
    - "社媒声量"
    - "reputation tracking"
  phrases:
    - "监控品牌舆情"
    - "长期舆情跟踪"
    - "social listening"
  contexts:
    - "指定品牌关键词、社媒平台和时间范围的监测"
    - "跨社交平台的品牌声誉与风险追踪"
when_not_to_use:
  - "单帖及评论串"
  - "单页分析"
  - "Amazon 评论批量分析"
  - "跨平台购买决策旅程"
input_schema:
  $schema: "https://json-schema.org/draft/2020-12/schema"
  type: object
  additionalProperties: false
  required: [output]
  properties:
    input:
      type: string
      minLength: 1
      description: 本地监听工具导出 CSV 路径。
    output:
      type: string
      minLength: 1
      description: 标准化 CSV 输出路径。
    format:
      type: string
      enum: [brandwatch, sprout, hootsuite, mention, brand24]
    platform:
      type: string
      enum: [twitter, reddit, all]
      description: canonical run.py 中仅生成本地 mock 数据；真实 API 采集由受限辅助脚本执行。
    query: { type: string }
    subreddit: { type: string }
    days: { type: integer, minimum: 1, default: 7 }
    verbose: { type: boolean, default: false }
  anyOf:
    - required: [input, format]
    - required: [platform]
output_schema:
  $schema: "https://json-schema.org/draft/2020-12/schema"
  type: object
  additionalProperties: false
  required: [output_file, records]
  properties:
    output_file: { type: string, minLength: 1 }
    records:
      type: array
      items:
        type: object
        additionalProperties: false
        required: [platform, date, mention, author, sentiment, engagement, content]
        properties:
          platform: { type: string }
          date: { type: string }
          mention: { type: string }
          author: { type: string }
          sentiment: { type: string, enum: [positive, neutral, negative, ""] }
          engagement: { type: integer, minimum: 0 }
          content: { type: string }
    report_text: { type: string }
runtime:
  allowed_tools:
    - filesystem.read
    - filesystem.write
    - http.reddit-api
    - http.twitter-api
  risk_level: medium
  side_effects:
    - external_network_request
    - local_file_write
  approval_required: true
  network_access: restricted
---

# Social Sentiment Tracker

Monitor brand sentiment and mentions across social media platforms including Twitter/X, Reddit, Instagram, and more.

## 适用场景

- 品牌舆情监测
- 社媒声量追踪
- 危机预警
- 营销活动效果评估
- KOL/UGC内容分析

## 使用方法

### 方式一：社媒监听工具（推荐，如可用）
1. 配置监听工具（Brandwatch, Sprout Social等）
2. 导出数据
3. 使用format-converter.py转换格式
4. 进行分析

### 方式二：平台API直连
1. 配置平台API凭证
2. 运行social-data-collector.py
3. 自动收集和分析

### 方式三：手动数据导入（独立模式）
1. 从平台手动收集提及
2. 使用manual-data-template.md格式
3. 上传CSV进行分析

## 输入

- **监听工具导出**: Brandwatch/Sprout/Hootsuite等导出文件
- **API数据**: Twitter/Reddit API获取的数据
- **手动录入**: 标准格式CSV（支持独立使用）
- **品牌关键词**: 监控主题
- **时间范围**: 分析周期

## 输出

- 声量趋势图
- 情感分析分布
- 热门话题识别
- KOL提及分析
- 舆情风险预警

## 示例

### 输入
```
品牌: XYZ Audio
监控平台: Twitter, Reddit, Instagram
时间范围: 30天
```

### 输出
```
## 社媒舆情报告

### 声量趋势
- 总提及: 1,234次
- 日均: 41次
- 峰值: 156次 (营销活动日)

### 情感分布
- 正面: 55%
- 中性: 30%
- 负面: 15%

### 热门话题
1. #XYZAudioCampaign (234次)
2. 续航问题讨论 (89次)
3. 开箱测评 (67次)

### 风险提示
⚠️ Reddit上有用户反馈连接问题，建议关注
```

## 注意事项

- **数据获取**: 支持监听工具、API直连、手动导入等多种方式
- **手动模板**: 见references/manual-data-template.md
- **格式转换**: 支持主流工具格式转换
- **隐私合规**: 遵守平台使用规范
- **实时性**: 取决于数据源

## 数据获取方式

| 方式 | 依赖 | 适用场景 |
|-----|------|---------|
| 监听工具 | 需订阅 | 全面监控 |
| API直连 | 需开发者账号 | 自动化 |
| 手动录入 | 无 | 小规模/快速分析 |
| 第三方导出 | 需工具导出 | 已有工具用户 |

见 `references/data-source-alternatives.md` 获取详细配置指南。

## 相关Skills

- [da-voc-sentiment-analyzer](./da-voc-sentiment-analyzer) - 站内评价分析
- [bm-marketing-content-suite](./bm-marketing-content-suite) - 内容营销优化

## When Not to Use

- 纯站内数据分析（使用voc-sentiment-analyzer）
- 没有任何社媒数据来源时
