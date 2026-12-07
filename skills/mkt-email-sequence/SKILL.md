---
name: mkt-email-sequence
description: |
  邮件营销序列自动化。提供欢迎序列、弃购挽回、复购激活、节日促销等邮件序列设计。
  Use when user needs automated email sequences, welcome flows, cart abandonment recovery, or re-engagement campaigns.
  Use when user mentions "邮件序列", "欢迎邮件", "弃购挽回", "复购激活", "邮件营销自动化".
  Do NOT use for cold outreach emails (use mkt-cold-email) or one-off transactional emails.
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
  - mkt-cold-email
  - mkt-copywriting
  - mkt-launch-strategy
ecommerce_domain:
  - 邮件营销
  - 客户留存
business_scenarios:
  - 新客户欢迎流程
  - 购物车弃购挽回
  - 老客户复购激活
  - 节日促销序列
input_requirements:
  - 邮件场景类型
  - 品牌调性指南
  - 产品/服务信息
  - 目标转化率
output_deliverables:
  - 邮件序列流程图
  - 各邮件文案
  - 发送时机建议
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

### 欢迎序列
- 新用户引导邮件（3-5封）
- 品牌故事介绍
- 首次购买激励
- 产品使用指南

### 弃购挽回
- 1小时/24小时/72小时触发
- 渐进式优惠策略
-  scarcity 策略（库存提醒）
- 最后机会邮件

### 复购激活
- 沉默客户唤醒
- 个性化产品推荐
- VIP专属优惠
- 会员升级邀请

### 节日促销
- 节日主题邮件
- 倒计时 urgency
- 早鸟/限时优惠
- 节后跟进

## When to Use

- Design automated welcome email sequences for new customers
- Create cart abandonment recovery flows
- Develop re-engagement campaigns for inactive customers
- Build holiday promotional email sequences

## When Not to Use

- Do NOT use for cold outreach emails (use mkt-cold-email instead)
- Do NOT use for one-off transactional emails
- Do NOT use for customer support responses
- Do NOT use for newsletter content creation

## Usage

```
# Design email sequence
Provide scenario type + product info + sequence length

# Optimize existing sequence
Provide current sequence data + target improvement areas

# Holiday promotion
Provide holiday + promotion intensity + product scope
```

## 输出示例

**弃购挽回序列（3封）**:

**邮件1** - 发送时机: 1小时后
主题: "忘记带走心仪的 [产品名]"
内容: 友好提醒，附产品图片，无优惠

**邮件2** - 发送时机: 24小时后
主题: "再不下单就卖光了"
内容: 库存紧张提醒，限时免邮

**邮件3** - 发送时机: 72小时后
主题: "最后机会：10% off 专属优惠"
内容: 最终折扣码，24小时过期

## 注意事项

1. **发送频率**: 避免过度发送导致退订
2. **个性化**: 使用客户姓名和购买历史
3. **移动端优化**: 60%+邮件在移动端打开
4. **合规性**: 遵守CAN-SPAM/GDPR等法规
