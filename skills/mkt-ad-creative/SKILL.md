---
name: mkt-ad-creative
description: |
  生成广告创意文案与创意概念。提供投放文案、多版本A/B测试文案、广告标题优化。
  Use when user needs Facebook/Google/TikTok ad copy, creative concept brainstorming, or multi-version test copy.
  Use when user mentions "广告文案", "投放文案", "创意概念", "A/B测试文案", "广告标题".
  Do NOT use for non-marketing content creation or general copywriting tasks better suited for mkt-copywriting.
version: "1.0.0"
complexity: "standard"
compatibility:
  claude: { status: "native" }
  kimi: { status: "native" }
  cursor: { status: "native" }
  gpt: { status: "bridge" }
  minimax: { status: "bridge" }
parent_skill: marketingskills
related_skills:
  - mkt-paid-ads
  - mkt-copywriting
  - mkt-launch-strategy
ecommerce_domain:
  - 品牌营销
  - GTM市场推广
business_scenarios:
  - 亚马逊站外引流广告
  - Facebook/Google广告投放
  - TikTok创意广告
  - 多版本A/B测试
input_requirements:
  - 产品信息与卖点
  - 目标受众画像
  - 品牌调性指南
  - 投放平台要求
output_deliverables:
  - 多版本广告文案
  - 创意概念方向
  - 广告标题选项
  - A/B测试方案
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

## 核心功能

### 投放文案生成
- 针对不同平台优化文案（Facebook、Google、TikTok等）
- 根据受众画像调整语言风格
- 突出产品核心卖点与独特价值

### 创意概念发想
- 提供多方向创意概念
- 结合热点与趋势
- 品牌调性一致性检查

### 多版本A/B测试文案
- 生成3-5个文案变体
- 不同角度与诉求点
- 测试建议与优先级

### 广告标题优化
- 高点击率标题公式
- 情感触发词应用
- 字符限制适配

## When to Use

- Generate ad copy for Facebook, Google, TikTok, and other platforms
- Create multiple variations for A/B testing
- Develop creative concepts for ad campaigns
- Optimize existing ad headlines for better CTR

## When Not to Use

- Do NOT use for general marketing copywriting (use mkt-copywriting instead)
- Do NOT use for email marketing sequences (use mkt-email-sequence instead)
- Do NOT use for organic social media content (use mkt-social-content instead)
- Do NOT use when user needs ad budget optimization (use mkt-paid-ads instead)

## Usage

```
# Generate ad copy
Provide product info + target audience + advertising platform

# A/B testing copy
Provide core selling points + desired testing angles

# Headline optimization
Provide existing headline + optimization goal (CTR/conversion)
```

## 输出示例

**输入**: 蓝牙耳机，目标受众25-35岁上班族，投放Facebook

**输出**:
- 版本A（功能导向）: "降噪黑科技，地铁秒变静音舱"
- 版本B（情感导向）: "通勤2小时，终于能听清播客"
- 版本C（价格导向）: "千元音质，三分之一价格"

## 注意事项

1. **平台合规**: 各平台广告政策不同，需人工审核
2. **品牌一致性**: 确保文案符合品牌调性
3. **本地化**: 多语言投放需二次本地化调整
