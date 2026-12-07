---
name: mkt-copywriting
description: |
  营销文案写作。提供销售文案、品牌故事、产品描述、Landing Page文案等营销内容创作。
  Use when user needs sales copy, brand storytelling, product descriptions, or landing page content.
  Use when user mentions "文案写作", "销售文案", "品牌故事", "产品描述", "landing page文案".
  中文补充：落地页文案、详情页卖点文案、宣传文案、卖点提炼、痛点解决型文案、
  注册转化文案、调性化文案。不适用：Amazon listing 优化（→ so-amazon-listing-optimizer）、
  广告素材概念（→ mkt-ad-creative）、邮件序列（→ mkt-email-sequence）。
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
  - mkt-ad-creative
  - mkt-email-sequence
  - mkt-social-content
  - mkt-cro-optimization
ecommerce_domain:
  - 品牌营销
  - 内容营销
business_scenarios:
  - 销售页面撰写
  - 产品详情页优化
  - 品牌故事塑造
  - 营销物料文案
input_requirements:
  - 产品/服务信息
  - 目标受众
  - 品牌调性
  - 文案目标（转化/品牌/教育）
output_deliverables:
  - 销售文案
  - 产品描述
  - 品牌故事
  - Landing Page文案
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

### 销售文案
- AIDA模型应用
- PAS（痛点-激化-解决）公式
- 社会证明植入
- 风险逆转策略

### 品牌故事
- 品牌起源故事
- 使命愿景阐述
- 创始人故事
- 用户成功故事

### 产品描述
- 功能-利益转换
- 场景化描述
- 对比优势突出
- 规格参数优化

### Landing Page文案
- 首屏价值主张
- 痛点共鸣区块
- 解决方案展示
- 行动召唤优化

## 文案框架

### AIDA框架
- **Attention**: 吸引注意力的标题
- **Interest**: 激发兴趣的开篇
- **Desire**: 建立欲望的详述
- **Action**: 明确的行动召唤

### PAS框架
- **Problem**: 点明痛点
- **Agitate**: 激化痛苦
- **Solution**: 提供解决方案

## When to Use

- Write sales copy for landing pages and sales materials
- Create brand stories and origin narratives
- Develop product descriptions for e-commerce
- Optimize landing page content for conversions

## When Not to Use

- Do NOT use for ad creative concepts (use mkt-ad-creative instead)
- Do NOT use for email sequences (use mkt-email-sequence instead)
- Do NOT use for social media content (use mkt-social-content instead)
- Do NOT use for technical documentation or user manuals

## Usage

```
# Sales copy
Provide product + target audience + core selling points + desired action

# Brand story
Provide brand background + founder story + brand values

# Product description
Provide product specifications + target platform + audience persona
```

## 输出示例

**Landing Page首屏文案**:

主标题: "告别[痛点]，开启[愿景]"
副标题: "[产品名]帮助[目标用户]在[时间]内实现[具体结果]，无需[常见障碍]"
CTA按钮: "立即开始免费试用"

## 注意事项

1. **受众优先**: 始终以受众语言写作，而非内部术语
2. **利益导向**: 强调利益而非功能
3. **简洁有力**: 删除冗余，每句话都应有价值
4. **测试迭代**: 重要文案应进行A/B测试
