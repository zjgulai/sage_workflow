---
name: mkt-cro-optimization
description: |
  转化率优化（CRO）。提供着陆页优化、转化漏斗分析、A/B测试方案、用户行为优化建议。
  Use when user needs conversion rate optimization, landing page improvements, or funnel analysis.
  Use when user mentions "CRO优化", "转化率提升", "着陆页优化", "转化漏斗", "A/B测试".
  Do NOT use for traffic acquisition or ad campaign management (use mkt-paid-ads).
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
  - mkt-copywriting
  - mkt-paid-ads
  - mkt-launch-strategy
ecommerce_domain:
  - 转化率优化
  - 用户体验
business_scenarios:
  - 着陆页转化率提升
  - 结账流程优化
  - 用户流失分析
  - CRO实验规划
input_requirements:
  - 当前转化数据
  - 页面/流程截图
  - 用户行为数据
  - 竞品参考
output_deliverables:
  - 着陆页优化建议
  - 转化漏斗分析报告
  - A/B测试方案
  - 优化优先级清单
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

### 着陆页优化
- 首屏价值主张评估
- 信任元素布局
- CTA按钮优化
- 页面元素优先级

### 转化漏斗分析
- 漏斗步骤识别
- 流失点诊断
- 摩擦点分析
- 数据驱动建议

### A/B测试方案
- 测试假设制定
- 测试优先级排序
- 测试设计规范
- 结果解读框架

### 用户行为优化
- 热力图分析建议
- 滚动深度优化
- 表单优化
- 移动端适配

## CRO框架

### LIFT模型
- **Value Proposition**: 价值主张清晰度
- **Relevance**: 与用户需求的相关性
- **Clarity**: 信息和行动的清晰度
- **Urgency**: 行动的紧迫感
- **Anxiety**: 减少用户顾虑
- **Distraction**: 消除干扰元素

## When to Use

- Optimize landing pages for higher conversion rates
- Analyze conversion funnels and identify drop-off points
- Design A/B tests for CRO experiments
- Improve user experience based on behavioral data

## When Not to Use

- Do NOT use for traffic acquisition (use mkt-paid-ads instead)
- Do NOT use for ad campaign management
- Do NOT use for SEO optimization
- Do NOT use for content marketing strategy

## Usage

```
# Landing page diagnosis
Provide page URL + current conversion rate + target audience

# Conversion funnel analysis
Provide funnel steps + step-by-step conversion rates + drop-off data

# A/B test planning
Provide test ideas list + traffic estimates + target improvement range
```

## 输出示例

**着陆页优化清单**:

高优先级:
- [ ] 主标题明确价值主张（5秒内理解）
- [ ] CTA按钮文案具体化（"免费试用14天" vs "提交"）
- [ ] 添加社会证明（客户logo/评价）
- [ ] 首屏加载速度 < 3秒

中优先级:
- [ ] 添加产品演示视频
- [ ] 优化表单字段数量
- [ ] 添加退出意图弹窗
- [ ] 移动端按钮尺寸优化

## 注意事项

1. **数据驱动**: 所有建议需基于数据，避免主观假设
2. **渐进优化**: CRO是持续过程，小改进累积大效果
3. **统计显著性**: A/B测试需达到统计显著性才下结论
4. **用户体验**: 转化优化不能以牺牲用户体验为代价
