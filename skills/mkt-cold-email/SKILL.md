---
name: mkt-cold-email
description: |
  冷邮件外联与跟进策略。提供B2B外联邮件、销售开发邮件、合作伙伴邀约、跟进序列设计。
  Use when user needs B2B cold outreach, sales development emails, or partnership invitations.
  Use when user mentions "冷邮件", "B2B外联", "销售开发", "cold outreach", "跟进邮件".
  Do NOT use for marketing email sequences (use mkt-email-sequence) or customer support emails.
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
  - mkt-email-sequence
  - mkt-copywriting
  - mkt-launch-strategy
ecommerce_domain:
  - B2B销售
  - 商务拓展
business_scenarios:
  - B2B潜在客户开发
  - 合作伙伴邀约
  - 媒体/网红联系
  - 投资人外联
input_requirements:
  - 目标客户画像
  - 价值主张
  - 联系人信息
  - 外联目的
output_deliverables:
  - 个性化冷邮件
  - 跟进序列
  - 回复模板
  - 外联策略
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

### 个性化冷邮件
- 基于客户背景的定制化开场
- 痛点共鸣与价值主张
- 清晰的行动召唤（CTA）
- 简洁有力的邮件结构

### 跟进序列
- 3-5封跟进邮件规划
- 渐进式价值提供
- 社会证明植入
- 最后机会邮件

### 回复模板
- 兴趣确认回复
- 异议处理回复
- 会议预约回复
- 礼貌拒绝处理

### 外联策略
- 最佳发送时间
- 主题行优化
- 发件人身份设置
- 个性化程度把控

## When to Use

- Create personalized cold emails for B2B outreach
- Design follow-up sequences for sales development
- Handle responses to cold outreach
- Develop outreach strategies for partnerships

## When Not to Use

- Do NOT use for marketing email automation (use mkt-email-sequence instead)
- Do NOT use for customer support email responses
- Do NOT use for transactional emails
- Do NOT use for newsletter content creation

## Usage

```
# Single cold email
Provide target customer info + value proposition + desired action

# Follow-up sequence
Provide first email + target reply rate + number of follow-ups

# Response handling
Provide customer reply content + outreach goal
```

## 输出示例

**冷邮件模板**:

主题: "[公司名] + [你的公司] - 潜在合作机会"

正文:
```
Hi [名字],

注意到 [公司名] 最近 [具体新闻/动态]，
想必团队正专注于 [相关挑战]。

我们帮助 [相似公司] 实现了 [具体结果]，
可能与贵公司当前方向契合。

能否安排15分钟快速交流？

[你的名字]
```

## 注意事项

1. **个性化程度**: 高个性化提升回复率，但需平衡效率
2. **遵守法规**: 确保符合反垃圾邮件法规
3. **退订处理**: 尊重退订请求，维护发件人信誉
4. **跟踪指标**: 监控打开率、回复率、会议预约率
