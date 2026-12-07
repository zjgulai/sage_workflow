---
name: mkt-launch-strategy
description: |
  产品发布策略与增长实验设计。提供GTM方案、冷启动策略、渠道分发、增长实验设计。
  Use when user needs go-to-market strategy, product launch planning, or growth experiment design.
  Use when user mentions "产品发布", "GTM策略", "冷启动", "增长实验", "launch plan".
  中文补充：发布计划、预热期、发布日、放大期、发布时间线、渠道安排、
  上市节奏、发布执行清单、growth experiment、launch timeline。
  Do NOT use for ongoing marketing operations or routine campaign management.
  边界：偏发布执行与增长实验（冷启动/渠道分发/增长实验）；GTM 战略全案
  （市场进入分析、定价策略、预算分配 → gtm-gtm-strategy-planner）。
version: "1.0.0"
complexity: "complex"
compatibility:
  claude: { status: "native" }
  kimi: { status: "native" }
  cursor: { status: "native" }
  gpt: { status: "bridge" }
  minimax: { status: "bridge" }
parent_skill: marketingskills
related_skills:
  - mkt-ad-creative
  - mkt-social-content
  - mkt-email-sequence
  - mkt-copywriting
ecommerce_domain:
  - 产品发布
  - GTM市场推广
business_scenarios:
  - 新产品上市
  - 新市场进入
  - 众筹/预售启动
  - 重大功能更新发布
input_requirements:
  - 产品信息
  - 目标市场
  - 竞争环境
  - 发布目标与时间
output_deliverables:
  - GTM完整方案
  - 发布时间线
  - 渠道策略
  - 增长实验计划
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

### GTM策略制定
- 市场定位与差异化
- 目标客户细分
- 定价策略建议
- 渠道优先级排序

### 冷启动策略
- 种子用户获取
- 病毒传播机制设计
- 早期用户激活
- 口碑传播策略

### 渠道分发方案
- 付费渠道规划
- 内容营销布局
- 合作/联盟营销
- PR/媒体策略

### 增长实验设计
- A/B测试规划
- 北极星指标定义
- 实验优先级矩阵
- 增长循环设计

## When to Use

- Plan go-to-market strategy for new product launches
- Design cold start strategies for acquiring initial users
- Develop growth experiments and testing frameworks
- Create channel distribution plans for product releases

## When Not to Use

- Do NOT use for ongoing marketing operations
- Do NOT use for routine campaign management
- Do NOT use for post-launch optimization (use mkt-cro-optimization instead)
- Do NOT use for day-to-day social media management

## Usage

```
# Complete launch plan
Provide product + target market + launch date + budget

# Growth experiments
Provide current growth bottlenecks + testable hypotheses

# Cold start
Provide target user persona + available resources
```

## 输出示例

**GTM时间线示例**:

**T-4周**: 预热期
- 着陆页上线 + 等候名单
- 社媒预热内容
- KOL合作确认

**T-2周**: 早鸟期
- 种子用户内测
- 产品 Hunt 准备
- PR稿件准备

**Launch Day**: 发布日
- 全渠道同步发布
- 产品 Hunt 上线
- 邮件序列触发

**T+2周**: 放大期
- 数据复盘
- 广告扩量
- 用户反馈收集

## 注意事项

1. **提前规划**: 产品发布需至少提前6-8周准备
2. **多部门协调**: 涉及产品、市场、销售、客服
3. **应急预案**: 准备技术故障、负面反馈的应对方案
4. **数据追踪**: 确保所有关键触点都有数据追踪
