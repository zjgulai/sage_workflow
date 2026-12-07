---
name: gtm-outreach-automation
description: |
  设计 GTM 外联自动化、个性化邮件序列、LinkedIn/达人/渠道触达节奏和 B2B 潜客开发流程。
  本技能用于 ICP -> prospect -> outreach -> cadence -> follow-up 全链路，用户提及
  "outreach automation"、"email sequence"、"influencer outreach"、"sales cadence"、
  "Klaviyo"、"Omnisend"、"Shopify CRM"、"partnership development" 或需要规模化触达时使用。
version: "1.0.1"
complexity: "standard"
compatibility:
  claude: { status: "native" }
  kimi: { status: "native" }
  cursor: { status: "native" }
  gpt: { status: "bridge" }
  minimax: { status: "bridge" }
source_signals:
  - core_skills_library/跨境电商AI skills 日报20260602.md: sales-skills value extraction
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

# Outreach Automation

将目标客群、潜客研究、个性化内容和跟进节奏组合成可执行的 GTM 触达系统。

## 适用场景

- KOL/网红合作开发
- B2B潜在客户开发
- 渠道合作拓展
- 媒体关系建立
- 联盟营销招募
- Shopify / WooCommerce 店铺邮件或 SMS 自动化前期方案
- 跨境品牌达人邀约、代理商拓展、B 端卖家冷启动

## 使用方法

1. 定义 ICP、目标名单来源和排除条件。
2. 对目标做轻量研究，抽取个性化变量。
3. 生成首封触达、跟进序列、回复处理和关闭归档话术。
4. 设计 cadence：渠道、间隔、触发条件、停止条件。
5. 输出效果追踪表，回看打开率、回复率、会议率、合作转化率。

## 路由链路

```text
ICP 定义 -> 潜客筛选 -> 个性化触达 -> 多渠道 cadence -> 回复分流 -> 效果复盘
```

调用边界：
- 需要画像建模时先接 `gtm-icp-profiler`。
- 需要品牌内容素材时接 `bm-marketing-content-suite` 或 `mkt-ad-creative`。
- 需要 CRM 自动化落地时，将本技能输出转化为 Klaviyo / Omnisend / HubSpot 流程配置草案。

## 输入

- 目标列表（KOL/企业/媒体）
- 合作提案
- 邮件/消息模板
- 个性化变量
- ICP 条件与排除条件
- 渠道限制与合规要求

## 输出

- 个性化 outreach 消息
- 跟进序列
- 回复模板
- 效果追踪表
- cadence 表：Day、渠道、触发条件、停止条件
- CRM 自动化流程草案（可选）

## 示例

### 输入
```
目标: 户外领域KOL (50人)
产品: 便携式蓝牙音箱
合作形式: 产品评测
```

### 输出
```
## Outreach消息

### 首封邮件模板
主题: 合作邀请 - XYZ Audio产品体验

Hi [Name],

关注到您在[平台]分享的户外内容...

[个性化内容]

希望邀请您体验我们的新品...

Best,
[Signature]

### 跟进序列
- Day 3: 温和跟进
- Day 7: 最后提醒
- Day 14: 关闭归档
```

## 质量门槛

- 每封触达都必须包含至少 1 个真实个性化变量，禁止纯模板群发。
- 每条 cadence 必须包含停止条件，避免对已拒绝或已回复对象继续自动跟进。
- 涉及邮件/SMS 时标注合规要求，例如退订入口、发送频率和隐私边界。
- 不自动发送消息；只生成可审核的触达资产和执行表。

## 注意事项

- 遵守反垃圾邮件法规
- 保持个性化，避免过度自动化
- 跟踪回复率优化

## 相关Skills

- [gtm-icp-profiler](./gtm-icp-profiler) - 目标画像
- [bm-marketing-content-suite](./bm-marketing-content-suite) - 内容支持

## When Not to Use

- 纯品牌内容营销
- 不需要个性化的群发
- 已经进入销售预测或管道复盘阶段（转用 GTM/销售分析类 skill）
