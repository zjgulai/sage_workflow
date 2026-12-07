---
name: gtm-icp-profiler
description: |
  Define and profile Ideal Customer Personas for targeted marketing and product development.
  Use when user mentions "customer persona", "ICP", "target audience", "buyer profile",
  "customer avatar", or requests help with understanding who to target and how to reach them.
  中文触发：理想客户画像、ICP、客户画像卡片、目标客群、买家画像、
  人群特征、使用场景、触达渠道、市场细分、B2B 客户画像、
  目标客户定义、营销定向、产品定位。
version: "1.0.0"
complexity: "standard"
compatibility:
  claude: { status: "native" }
  kimi: { status: "native" }
  cursor: { status: "native" }
  gpt: { status: "bridge" }
  minimax: { status: "bridge" }
input_schema:
  $schema: https://json-schema.org/draft/2020-12/schema
  type: object
  additionalProperties: true
  properties:
    input:
      type: string
      minLength: 1
    output:
      type: string
      minLength: 1
    model:
      type: string
      minLength: 1
    api_key:
      type: string
      minLength: 1
    format:
      type: string
      minLength: 1
  required:
  - input
output_schema:
  $schema: https://json-schema.org/draft/2020-12/schema
  type: object
  additionalProperties: true
  description: Typed object envelope returned by the canonical core.py/run.py entrypoint; field-level refinements may narrow this baseline.
  properties:
    result: {}
    report_text:
      type: string
    output_file:
      type: string
runtime:
  allowed_tools:
  - filesystem.read
  - filesystem.write
  - llm.openai-compatible
  risk_level: medium
  side_effects:
  - external_provider_request
  - local_file_write
  approval_required: true
  network_access: restricted
---

# ICP Profiler

Define detailed Ideal Customer Profiles to guide marketing, sales, and product decisions.

## 适用场景

- 目标客户画像定义
- 市场细分
- 营销定向
- 产品定位
- 渠道选择

## 使用方法

1. 输入产品/市场信息
2. 提供现有客户数据（如有）
3. 获取ICP画像

## 输入

- 产品/服务信息
- 现有客户数据
- 市场调研数据
- 竞品客户分析

## 输出

- ICP画像卡片
- 人口统计特征
- 行为特征
- 痛点与需求
- 购买动机
- 触达渠道建议

## 示例

### 输入
```
产品: 便携式蓝牙音箱
市场: 美国
价格: $49.99
```

### 输出
```
## ICP画像

### 基础信息
- 年龄: 25-40岁
- 收入: $50K-$100K
- 地域: 城市及郊区
- 职业: 年轻专业人士、创意工作者

### 行为特征
- 活跃平台: Instagram, YouTube
- 兴趣: 户外活动、音乐、科技
- 购买习惯: 线上研究、评价驱动

### 痛点
- 现有产品续航不足
- 户外使用不够耐用
- 音质与便携难兼得

### 触达渠道
- 社媒广告 (Instagram/Facebook)
- KOL合作 (户外/科技博主)
- 户外活动赞助
```

## 注意事项

- 基于数据而非假设
- 定期更新画像
- 可创建多个细分ICP

## 相关Skills

- [gtm-gtm-strategy-planner](./gtm-gtm-strategy-planner) - 上市策略
- [bm-marketing-content-suite](./bm-marketing-content-suite) - 内容定向
- [bm-brand-voice-extractor](./bm-brand-voice-extractor) - 语调匹配

## When Not to Use

- 已有明确目标客群
- 纯产品功能开发
