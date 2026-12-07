---
name: da-ecom-insights
description: |
  从电商订单/销售 CSV 生成经营复盘、KPI 树拆解和行动建议。本技能用于跨境电商销售复盘、
  GMV/转化率/AOV/复购率分析、30d/90d/365d 业务 review、REVIEW.md 报告生成、
  retention 追问、红绿异常信号标注，以及用户提及 "sales review"、"business report"、
  "KPI breakdown"、"/ecom review" 或需要用真实数据做电商经营诊断时。
version: "1.0.1"
complexity: "complex"
compatibility:
  claude: { status: "native" }
  kimi: { status: "native" }
  cursor: { status: "native" }
  gpt: { status: "bridge" }
  minimax: { status: "bridge" }
source_signals:
  - core_skills_library/跨境电商AI skills 日报20260602.md: claude-ecom value extraction
input_schema:
  $schema: https://json-schema.org/draft/2020-12/schema
  type: object
  additionalProperties: true
  properties:
    input_path:
      type: string
      minLength: 1
    file_path:
      type: string
      minLength: 1
    period_start:
      type: string
      minLength: 1
    period_end:
      type: string
      minLength: 1
    window_days:
      type: integer
    top_n:
      type: integer
    encoding:
      type: string
      minLength: 1
  anyOf:
  - required:
    - input_path
  - required:
    - file_path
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

# E-Commerce Insights

将订单、销售、客户或渠道 CSV 转化为可执行的电商经营复盘报告。

核心原则：**计算层先给出可复核数字，语言模型只做解释、归因和行动建议**。禁止在缺少数据字段或口径不明确时编造 GMV、转化率、AOV、复购率、留存率或增长率。

## 适用场景

- 周/月度销售复盘
- GMV-转化率-AOV趋势分析
- KPI分解与归因
- 新客vs回购客分析
- 业绩诊断与行动建议
- 30d/90d/365d 多时间窗口业务 review
- retention、复购、渠道 ROI 的专项追问

## 使用方法

1. 读取 CSV 字段，先识别订单、客户、金额、时间、渠道、SKU、国家、退款等核心列。
2. 明确分析周期，默认同时输出 30d / 90d / 365d 三档视角。
3. 先完成确定性计算，再生成文字报告；若字段缺失，列出缺口并降级输出。
4. 输出 `REVIEW.md` 风格报告，包含执行摘要、KPI 树、红绿信号、归因和行动队列。

## 数据质量门槛

- 日期字段不可解析时，停止趋势和留存结论，只输出字段修复建议。
- 缺少客户 ID 时，不计算复购率和新老客拆分。
- 缺少订单金额时，不计算 GMV、AOV 和渠道 ROI。
- 样本量过小或时间窗口不完整时，标注低可信度，不输出强结论。
- 所有百分比变化必须说明对比基准，例如 vs 上月、vs 上季、vs 目标。

## 输入

- 订单CSV文件
- 分析周期
- 目标KPI基准
- 历史对比数据（可选）
- 渠道、广告或 CRM 标签（可选）

## 输出

- REVIEW.md完整报告
- KPI分解树
- 红绿信号标注
- 归因分析
- 行动建议清单
- 数据缺口与口径说明
- 可信度与验证建议

## 报告结构

```markdown
# E-Commerce Business Review

## Executive Summary
## Data Scope and Quality Gate
## KPI Tree
## 30d / 90d / 365d Trend Review
## Red / Green Signals
## Root Cause Hypotheses
## Priority Action Plan
## Metrics to Recheck Next Cycle
```

## KPI 树

| 层级 | 指标 | 说明 |
|---|---|---|
| 北极星 | GMV / Revenue | 先按真实订单金额计算，必要时拆分退款口径 |
| 增长来源 | Traffic / Conversion / AOV | 数据中没有流量时只分析订单侧 proxy |
| 客户质量 | New vs Returning / Retention | 需要客户 ID 或邮箱哈希 |
| 商品结构 | SKU / Category / Country | 用于定位增长或下滑驱动因子 |
| 行动结果 | Revenue impact / Confidence | 每条建议必须能回看验证 |

## 示例

### 输入
```
CSV文件: orders_2026_q1.csv
分析周期: 90天
目标ACoS: 25%
```

### 输出
```
## 90天业务复盘报告

### 核心指标
- GMV: $1.2M (↑15% vs 上季)
- 转化率: 12.3% (↓0.5% vs 目标)
- AOV: $45.6 (↑8%)

### 诊断发现
🔴 转化率低于目标：主因移动端体验问题
🟢 AOV提升：捆绑销售策略奏效

### 行动建议
1. 优化移动端结账流程
2. 扩大高转化产品库存
3. 调整广告预算分配
```

## 注意事项

- 支持Amazon/Shopify/独立站数据格式
- 数据脱敏后再上传
- 大文件建议分批次分析
- 经营报告不是看图说话；先验证字段、口径和计算结果，再写结论

## 相关Skills

- [scm-inventory-forecaster](./scm-inventory-forecaster) - 基于销售预测库存
- [so-amazon-ppc-analyzer](./so-amazon-ppc-analyzer) - 广告表现分析
- [da-voc-sentiment-analyzer](./da-voc-sentiment-analyzer) - 用户评价分析

## When Not to Use

- 实时数据分析（本Skill基于批量CSV）
- 非电商业务数据
- 没有任何订单或销售数据、只要求泛泛经营建议
