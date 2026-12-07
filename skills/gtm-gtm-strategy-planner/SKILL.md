---
name: gtm-gtm-strategy-planner
description: |
  Plan and execute Go-to-Market strategies for product launches and market expansion.
  Use when user mentions "GTM strategy", "market entry", "product launch",
  "go to market", or requests help with planning market entry and launch strategies.
  中文触发：GTM 策略、市场进入、上市策略、渠道策略、定价策略、上市时间表、
  KPI 指标、物料清单、预算分配、新品上市规划、新市场进入、出海首发、
  产品发布策略。
  不适用：发布预热-放大执行时间线、增长实验设计、冷启动打法
  （→ mkt-launch-strategy）；本 skill 偏市场进入战略与 GTM 全案文档。
version: "1.0.0"
complexity: "complex"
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

# GTM Strategy Planner

Comprehensive Go-to-Market strategy planning for product launches and market expansion.

## 适用场景

- 新品上市规划
- 新市场进入
- 渠道策略制定
- 定价策略
- 上市物料准备

## 使用方法

1. 定义产品/市场
2. 输入研究结果
3. 获取GTM计划

## 输入

- 产品信息
- 目标市场
- 竞品分析
- ICP画像
- 预算范围

## 输出

- GTM策略文档
- 渠道计划
- 定价建议
- 上市时间表
- 物料清单
- KPI指标

## 示例

### 输入
```
产品: 便携式蓝牙音箱
目标市场: 美国
预算: $50K
```

### 输出
```
## GTM策略计划

### 市场进入策略
- 渠道: Amazon首发 + DTC独立站
- 定价: $49.99 (中端定位)
- 首发: Q2开始

### 上市时间表
- M-4: Listing准备
- M-2: 营销内容制作
- M-1: KOL合作启动
- M0: 正式上市
- M+1: 广告全面投放

### 预算分配
- 广告: 60%
- KOL: 25%
- 内容: 15%

### KPI
- 首月销售: 1000件
- ACoS: <30%
- 评价数: 50+
```

## 注意事项

- 策略需根据市场反馈调整
- 预留测试预算
- 关注合规要求

## 相关Skills

- [pp-product-research-matrix](./pp-product-research-matrix) - 选品数据
- [gtm-icp-profiler](./gtm-icp-profiler) - 客户画像
- [bm-marketing-content-suite](./bm-marketing-content-suite) - 物料准备

## When Not to Use

- 纯内容营销（使用marketing-content-suite）
- 日常运营优化
