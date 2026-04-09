---
name: scm-logistics-tracker
description: |
  Track and monitor logistics shipments across multiple carriers and routes.
  Use when user mentions "shipment tracking", "logistics monitoring", "delivery status",
  "freight tracking", or requests help with tracking packages and shipments.
version: "1.0.0"
complexity: "minimal"
compatibility:
  claude: { status: "native" }
  kimi: { status: "native" }
  cursor: { status: "native" }
  gpt: { status: "bridge" }
  minimax: { status: "bridge" }
---

# Logistics Tracker

Simple and efficient logistics tracking across multiple carriers.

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

- [so-ecommerce-price-monitor](./so-ecommerce-price-monitor) - 物流成本对比

## When Not to Use

- 复杂供应链管理（使用inventory-forecast-expert）
- 供应商评估（使用supplier-evaluation）
