---
name: mkt-main-hub
description: |
  营销技能包主协调器，整合广告创意、付费优化、社媒内容、邮件营销、增长策略等营销技能。
  Use when user needs coordinated marketing support across multiple channels or is unsure which specific marketing skill to use.
  Use when user mentions "营销技能包", "营销自动化", "全渠道营销", "营销工作流".
  Do NOT use when user has a specific, single-skill need (route to specific sub-skills instead).
version: "2.0.0"
complexity: "complex"
compatibility:
  claude: { status: "native" }
  kimi: { status: "native" }
  cursor: { status: "native" }
  gpt: { status: "bridge" }
  minimax: { status: "bridge" }
source:
  github: "https://github.com/coreyhaines31/marketingskills"
  author: "coreyhaines31"
ecommerce_domain:
  - 品牌营销
  - GTM市场推广
business_scenarios:
  - 营销活动整体规划
  - 多技能协调调用
  - 营销工作流编排
input_requirements:
  - 营销目标
  - 产品信息
  - 目标受众画像
  - 预算与时间框架
output_deliverables:
  - 营销策略方案
  - 子Skill调用建议
  - 工作流编排指南
---

## 简介

`mkt-main-hub` 是营销技能包的主协调器，负责统筹以下9个专业营销子Skill：

| Skill | 功能 | 触发场景 |
|-------|------|---------|
| [mkt-ad-creative](./mkt-ad-creative) | 广告创意生成 | 需要广告文案、创意概念 |
| [mkt-paid-ads](./mkt-paid-ads) | 付费广告优化 | 需要预算分配、出价策略 |
| [mkt-social-content](./mkt-social-content) | 社媒内容生成 | 需要社媒帖子、内容日历 |
| [mkt-email-sequence](./mkt-email-sequence) | 邮件营销序列 | 需要欢迎/弃购/复购邮件 |
| [mkt-cold-email](./mkt-cold-email) | 冷邮件外联 | 需要B2B外联、销售开发 |
| [mkt-launch-strategy](./mkt-launch-strategy) | 产品发布策略 | 需要GTM方案、增长实验 |
| [mkt-copywriting](./mkt-copywriting) | 文案写作 | 需要销售文案、品牌故事 |
| [mkt-competitor-alternatives](./mkt-competitor-alternatives) | 竞品替代方案 | 需要竞品分析、差异化定位 |
| [mkt-cro-optimization](./mkt-cro-optimization) | CRO优化 | 需要转化率提升、着陆页优化 |

## 子Skill关联关系

```
marketingskills (主协调器)
├── mkt-ad-creative ──────┬──→ mkt-paid-ads
│                         └──→ mkt-copywriting
├── mkt-paid-ads ─────────┬──→ mkt-ad-creative
│                         └──→ mkt-cro-optimization
├── mkt-social-content ───┬──→ mkt-ad-creative
│                         └──→ mkt-copywriting
├── mkt-email-sequence ───┬──→ mkt-cold-email
│                         └──→ mkt-copywriting
├── mkt-cold-email ───────┬──→ mkt-email-sequence
│                         └──→ mkt-copywriting
├── mkt-launch-strategy ──┬──→ mkt-ad-creative
│                         ├──→ mkt-social-content
│                         ├──→ mkt-email-sequence
│                         └──→ mkt-copywriting
├── mkt-copywriting ──────┬──→ mkt-ad-creative
│                         ├──→ mkt-email-sequence
│                         └──→ mkt-social-content
├── mkt-competitor-alternatives ──→ mkt-copywriting
└── mkt-cro-optimization ─┬──→ mkt-copywriting
                          └──→ mkt-paid-ads
```

## When to Use

- Coordinate multi-channel marketing campaigns requiring multiple skills
- Route users to appropriate sub-skills when needs are unclear
- Orchestrate complex marketing workflows across different channels
- Provide integrated marketing strategy across all touchpoints

## When Not to Use

- Do NOT use when user has a specific, single-skill need (route to specific sub-skills instead)
- Do NOT use for simple, one-off content requests
- Do NOT use when user explicitly requests a specific marketing skill
- Do NOT use for technical implementation tasks

## Usage

### Direct Sub-Skill Invocation
When requirements are clear, invoke specific sub-skills directly:

```
# Generate ad copy
Use mkt-ad-creative: wireless headphones, target audience 25-35 office workers

# Design email sequence
Use mkt-email-sequence: cart abandonment scenario, e-commerce product

# Develop launch strategy
Use mkt-launch-strategy: SaaS new product, target North American market
```

### Coordinator Routing
When requirements are unclear or multi-skill coordination is needed:

```
I need marketing planning for a new product
→ Coordinator analyzes requirements
→ Recommends mkt-launch-strategy + mkt-ad-creative + mkt-social-content
→ Outputs integrated plan
```

### Workflow Orchestration
Complex marketing projects can orchestrate multi-skill workflows:

**New Product Launch Workflow**:
1. `mkt-competitor-alternatives` → Competitor analysis and positioning
2. `mkt-launch-strategy` → GTM strategy and timeline
3. `mkt-copywriting` → Core copy creation
4. `mkt-ad-creative` → Ad creative generation
5. `mkt-email-sequence` → Email sequence design
6. `mkt-social-content` → Social content calendar
7. `mkt-cro-optimization` → Landing page optimization

## Typical Use Cases

### Use Case 1: Cross-border E-commerce Full-channel Launch
Goal: Launch new product on Amazon + independent site simultaneously

Skill chain:
1. `mkt-competitor-alternatives` → Competitive positioning
2. `mkt-launch-strategy` → Overall GTM
3. `mkt-ad-creative` → Facebook/Google ads
4. `mkt-email-sequence` → Pre-launch email sequence
5. `mkt-social-content` → Instagram/TikTok content
6. `mkt-cro-optimization` → Independent site conversion optimization

### Use Case 2: B2B SaaS Cold Start
Goal: Acquire first enterprise customers

Skill chain:
1. `mkt-competitor-alternatives` → Differentiation positioning
2. `mkt-copywriting` → Website copy
3. `mkt-cold-email` → Outreach email sequence
4. `mkt-cro-optimization` → Landing page optimization
5. `mkt-launch-strategy` → Growth experiment design

### Use Case 3: E-commerce Major Promotion
Goal: Black Friday/Double 11 marketing campaign

Skill chain:
1. `mkt-launch-strategy` → Promotion strategy
2. `mkt-ad-creative` → Promotional ad creative
3. `mkt-email-sequence` → Promotional email sequence
4. `mkt-social-content` → Social countdown content
5. `mkt-paid-ads` → Paid advertising optimization
