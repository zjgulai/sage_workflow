---
name: mkt-paid-ads
description: |
  付费广告账户审计、预算分配、出价策略、受众优化和 ROAS 提升。本技能用于 Google Ads、
  Meta Ads、TikTok Ads、YouTube、LinkedIn、Amazon Ads 等多平台投放诊断，尤其是用户提及
  "广告审计"、"ads audit"、"ROAS提升"、"预算分配"、"出价策略"、"受众优化"、
  "0-100健康评分" 或需要把广告账户问题转化为优先行动计划时。
  中文补充：多平台广告账户审计、预算重分配、跨平台投放诊断、
  多账户一起审、ROAS 不达标、浪费花费识别、Google+Meta+TikTok 联合审计、
  多渠道预算分配、预算怎么分、渠道预算比例、账户问题诊断、
  受众分层、lookalike、再营销受众、受众太泛、受众方案设计。
  不适用：Amazon SP/SB/SD 广告结构、自动手动分层、否定词与搜索词报告
  （→ so-amazon-ppc-analyzer）；本 skill 偏 Google/Meta/TikTok 等多平台账户。
version: "1.0.1"
complexity: "standard"
compatibility:
  claude: { status: "native" }
  kimi: { status: "native" }
  cursor: { status: "native" }
  gpt: { status: "bridge" }
  minimax: { status: "bridge" }
source_signals:
  - core_skills_library/跨境电商AI skills 日报20260602.md: claude-ads value extraction
parent_skill: marketingskills
related_skills:
  - mkt-ad-creative
  - mkt-cro-optimization
  - mkt-launch-strategy
ecommerce_domain:
  - 品牌营销
  - GTM市场推广
business_scenarios:
  - 广告账户优化
  - 预算重新分配
  - 受众定向调整
  - 投放数据分析
input_requirements:
  - 历史投放数据
  - 当前预算与ROAS
  - 目标受众信息
  - 竞品投放情况
output_deliverables:
  - 预算分配建议
  - 出价策略方案
  - 受众优化建议
  - 投放数据分析报告
input_schema:
  $schema: https://json-schema.org/draft/2020-12/schema
  type: object
  additionalProperties: true
  required:
  - platform_data
  properties:
    platform_data:
      type: object
      additionalProperties: true
    total_budget:
      type: number
    target_roas:
      type: number
    config:
      type: object
      additionalProperties: true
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
  risk_level: low
  side_effects:
  - local_file_write
  approval_required: true
  network_access: denied
---

审计并优化多平台付费广告账户，把预算、出价、受众、素材和转化追踪问题转化为可执行的优先行动计划。

## 核心功能

### 多平台广告账户审计
- 按平台拆分 Google / Meta / TikTok / YouTube / LinkedIn / Amazon Ads 的账户结构、预算、转化追踪、素材、受众和搜索词问题
- 输出 0-100 加权健康评分，评分只表达排查优先级，不包装为真实业务收益
- 将问题拆成 P0 追踪口径错误、P1 浪费花费、P2 扩量机会、P3 素材和受众优化

### 预算分配策略
- 多渠道预算分配模型
- 季节性预算调整
- 新产品/成熟产品差异化预算

### 出价策略优化
- CPC/CPM/CPA出价建议
- 自动出价 vs 手动出价
- 分时段出价调整

### 受众定向优化
- 受众分层策略
- Lookalike受众扩展
- 再营销受众设置

### 投放数据分析
- 关键指标解读（ROAS、CPA、CTR）
- 数据异常诊断
- 优化建议优先级

## 审计工作流

1. 先确认平台、目标、归因窗口、转化事件和数据周期。
2. 先检查转化追踪和数据口径；追踪错误时停止 ROI 结论。
3. 按平台扫描账户结构、预算分配、出价策略、受众、素材和落地页入口。
4. 输出健康评分、证据截图/字段、风险等级和建议动作。
5. 只提供建议，不直接自动改预算、出价、否定词或账户设置。

## When to Use

- Optimize advertising budget allocation across channels
- Develop bidding strategies for paid campaigns
- Refine audience targeting for better ROAS
- Analyze paid campaign performance data
- Audit multi-platform ad accounts and produce a weighted health score
- Convert paid media findings into a prioritized action queue

## When Not to Use

- Do NOT use for ad creative copywriting (use mkt-ad-creative instead)
- Do NOT use for organic social media content
- Do NOT use for landing page optimization (use mkt-cro-optimization instead)
- Do NOT use for email marketing
- Do NOT use when the user expects automatic campaign execution without human approval

## Usage

```
# Budget optimization
Provide historical data + total budget + target ROAS

# Audience optimization
Provide existing audience data + conversion data

# Bidding strategy
Provide platform + competitive environment + target cost
```

## 输出示例

**预算分配建议**:
- Facebook: 40%（成熟渠道，稳定ROAS）
- Google: 35%（高意图流量）
- TikTok: 25%（测试新渠道）

**广告健康评分**:
- Overall: 72/100
- Tracking: 90/100
- Budget waste: 58/100
- Creative fatigue: 61/100
- Priority action: 先修复高花费低转化广告组，再扩量高 ROAS 受众

## 注意事项

1. **数据依赖**: 需要足够的历史数据支撑建议
2. **平台差异**: 不同平台算法和最佳实践不同
3. **持续优化**: 建议每周回顾数据并调整
4. **人工确认**: 预算、出价、暂停和否定词操作必须由投放负责人确认后执行
