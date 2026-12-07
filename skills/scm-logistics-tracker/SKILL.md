---
name: scm-logistics-tracker
description: |
  Track and monitor logistics shipments across multiple carriers and routes.
  Use when user mentions "shipment tracking", "logistics monitoring", "delivery status",
  "freight tracking", or requests help with tracking packages and shipments.
  中文触发：物流追踪、单号查询、快递到哪了、派送状态、清关查询、海运跟踪、
  运单号查询、签收状态、分拨中心、物流时效查询、客户催件。
  不适用：物流路线优化与成本测算（→ scm-logistics-optimizer）、库存预测
  （→ scm-inventory-forecaster）、供应商评估（→ scm-supplier-evaluator）。
version: "1.0.0"
complexity: "minimal"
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
    tracking_history:
      type: array
      items:
        type: object
  required:
  - tracking_history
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

# Logistics Tracker

Simple and efficient logistics tracking across multiple carriers.

> 使用边界：它只做执行态物流追踪和异常可视化，不做路线规划、成本测算或承运商决策；这些任务交给 `scm-logistics-optimizer`。

## 适用场景

- 物流状态追踪
- 异常预警
- 到货时间预测
- 物流商对比
- 月度物流分析

## 使用方法

1. 提供物流单号
2. 指定承运商
3. 获取追踪信息

## 输入

- 物流单号
- 承运商名称
- 发货/目的地

## 输出

- 物流状态更新
- 预计到达时间
- 异常提醒
- 承运商表现

## 示例

### 输入
```
单号: 1Z999AA10123456784
承运商: UPS
```

### 输出
```
## 物流追踪

### 状态
- 当前: 运输中
- 位置: 洛杉矶分拣中心
- 预计到达: 2026-04-12

### 轨迹
4/9 - 已揽收 - 深圳
4/10 - 已出口 - 香港
4/11 - 运输中 - 洛杉矶
```

## 相关Skills

- [so-ecommerce-price-monitor](../so-ecommerce-price-monitor) - 物流成本对比
- [scm-logistics-optimizer](../scm-logistics-optimizer) - 物流方案设计与成本时效权衡

## When Not to Use

- 复杂供应链管理（使用 `scm-inventory-forecaster`）
- 物流路线/承运商方案优化（使用 `scm-logistics-optimizer`）
- 供应商评估（使用 `scm-supplier-evaluator`）
