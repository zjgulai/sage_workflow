---
name: pp-competitor-intelligence
description: |
  Gather and analyze competitive intelligence from multiple sources.
  Use when user mentions "competitor analysis", "competitive research", "market intelligence",
  "competitor strategy", or requests help with understanding competitor positioning and tactics.
  中文触发：竞品分析、竞争格局、竞品定位、定价策略对比、渠道覆盖、
  营销打法、差异化卖点、新品线拆解、市场情报、头部竞品摸底、
  竞品档案、竞争策略分析、市场进入决策。
version: "1.1.0"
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

# Competitor Intelligence

Comprehensive competitor research and analysis to inform strategic decisions.

## 竞争格局模式

当用户要求的不是单个竞品档案，而是市场竞争结构、定位空白、进入机会、战略建议或“哪些方向不应做”时，启用竞争格局模式。

竞争格局模式必须输出：

- 分析深度等级：L1 快速扫描、L2 标准分析、L3 战略级分析。
- 行业竞争结构：至少包含 Five Forces 或等价结构判断。
- 竞争定位：3-5 个关键竞品、定位图、空白点。
- 反向洞察：至少 1 条“看似机会但不应做”或“看似弱但高风险”的判断。
- 战略建议：明确 `应做` 和 `不应做`。

## 适用场景

- 竞品档案建立
- 竞争策略分析
- 定价策略制定
- 差异化定位
- 市场进入决策

## 使用方法

1. 确定主要竞品
2. 收集竞品信息
3. 获取情报分析报告

如果任务是竞争格局分析，按 `references/landscape-analysis-rules.md` 执行，不要只输出竞品卡片。

## 输入

- 竞品列表
- 情报来源（网站/报告/评价）
- 分析维度要求
- 自身产品对比基准

## 输出

- 竞品档案卡片
- 能力对比矩阵
- 策略洞察
- 威胁评估
- 应对建议
- 竞争格局摘要
- 定位空白和不可做方向

## 示例

### 输入
```
竞品: BrandA, BrandB, BrandC
分析维度: 产品特性, 价格, 渠道, 营销
```

### 输出
```
## 竞品情报报告

### BrandA
- 定位: 高端市场
- 价格: $79.99 (溢价30%)
- 渠道: 直营+亚马逊
- 优势: 品牌知名度高
- 弱点: 产品创新慢

### 竞争格局
- 价格带分布: [图示]
- 功能对比: [矩阵]
- 份额估算: BrandA 25%, BrandB 18%

### 建议
差异化机会: 中端市场+创新功能
```

## 注意事项

- 遵守竞争情报伦理
- 仅使用公开信息
- 注意信息时效性
- 竞争格局任务必须包含反向观点，避免只输出看似积极的机会点

## 相关Skills

- [so-amazon-competitor-monitor](./so-amazon-competitor-monitor) - Amazon专项监控
- [pp-product-research-matrix](./pp-product-research-matrix) - 选品决策
- [company-research](../company-research) - 公司级尽调，不替代竞品矩阵

## When Not to Use

- 需要实时价格监控（使用ecommerce-price-monitor）
- 需要公司融资、估值、团队、诉讼尽调（使用 `company-research`）
- 需要 SKU 级详情页采集与硬校验（使用 `cross-border-product-selection`）
- 非法情报获取
