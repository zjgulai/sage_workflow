---
name: ecom-monthly-review
description: |
  电商月度复盘分析。输入30天订单CSV，输出月度KPI报告、趋势分析、环比对比、问题诊断。
  使用当用户需要进行月度经营复盘、分析月度销售趋势、评估KPI完成情况时。
  不适用场景：少于7天或超过90天的数据、仅需简单统计无需分析、非电商订单数据。
  触发关键词：月度复盘、月报分析、KPI诊断、月度总结、环比分析、月度经营报告、月度KPI、月度销售分析、月度运营会议、
  本月/这个月销售额、月度订单量趋势、月度经营分析
version: "1.1.0"
complexity: "standard"
compatibility:
  claude: { status: "native" }
  kimi: { status: "native" }
  cursor: { status: "native" }
  gpt: { status: "bridge" }
  minimax: { status: "bridge" }
parent_skill: ecom-main-hub
related_skills:
  - ecom-daily-report
  - ecom-quarterly-strategy
  - ecom-csv-processor
source:
  github: "https://github.com/takechanman1228/claude-ecom"
  author: "takechanman1228"
ecommerce_domain:
  - 数据洞察
  - 月度运营
business_scenarios:
  - 月度经营复盘
  - KPI完成度评估
  - 销售趋势分析
  - 月度运营会议
input_requirements:
  - 30天订单CSV文件
  - 上月同期数据（用于环比）
  - 月度目标设定值
output_deliverables:
  - 月度KPI报告
  - 趋势分析图表（文本描述）
  - 环比对比分析
  - 问题诊断与建议
input_schema:
  $schema: https://json-schema.org/draft/2020-12/schema
  type: object
  additionalProperties: true
  properties:
    kpis:
      type: object
      additionalProperties: true
    targets:
      type: object
      additionalProperties: true
  required:
  - kpis
  - targets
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

## 何时使用 / When to Use

- 需要进行月度电商经营复盘
- 分析月度销售趋势和增长驱动因素
- 评估KPI完成情况（销售额、订单量、客单价等）
- 对比本月与上月数据（环比分析）
- 诊断未达标指标的原因
- 准备月度运营会议材料

## 何时不该使用 / When Not to Use

- 数据时间跨度少于7天（请使用 ecom-daily-report）
- 数据时间跨度超过90天（请使用 ecom-quarterly-strategy）
- 仅需简单统计数据，无需深度分析
- 非电商订单数据（如线下销售、B2B订单）
- 实时数据监控场景

## 核心功能

### KPI完整分析
- 销售额达成率分析
- 订单量增长分析
- 客单价变化分析
- 转化率趋势分析
- 复购率统计

### 趋势深度分析
- 日销售趋势线分析
- 周中vs周末对比
- 增长/下降原因分析
- 季节性因素识别

### 环比对比
- 与上月同期对比
- 同比增长分析
- 关键指标变化率
- 趋势判断（上升/下降/持平）

### 问题诊断
- 未达标指标分析
- 异常波动原因
- 潜在风险识别
- 改进建议

## 使用方法

```
# 月度复盘
提供本月30天CSV + 上月数据 → 输出月度复盘报告

# KPI诊断
提供CSV + 月度目标 → 输出KPI完成度分析

# 趋势分析
提供多月份CSV → 输出趋势分析报告
```

## 输出示例

**月度复盘报告结构**:
```
📊 2026年3月 经营复盘报告
━━━━━━━━━━━━━━━━━━━━━━━━━━━

【KPI概览】
销售额: ¥3,856,000 (目标: ¥4,000,000) - 达成率 96.4%
订单量: 10,240单 (↑15.3% vs 2月)
客单价: ¥376.6 (↑5.2%)
转化率: 3.1% (↑0.3pp)

【趋势分析】
- 整体呈上升趋势，第3周达到峰值
- 周末销售占比42%，高于工作日
- 促销活动期间转化率提升28%

【问题诊断】
⚠️ 销售额未达目标 (-3.6%)
原因分析:
1. 第三周流量下降12%
2. SKU-A123缺货3天，损失约¥200k

【行动建议】
1. 加强第三周流量投放
2. 优化库存预警机制
3. 提升高客单价SKU曝光
```

## 测试与验证

### 基本功能测试
```
1. 提供30天订单CSV + 上月数据 → 检查环比计算是否正确
2. 提供含大促活动的月份 → 检查异常标记是否准确
3. 提供未达标数据 → 检查问题诊断是否到位
```

### 预期输出验证
- KPI指标是否完整（销售额、订单量、客单价、转化率、复购率）
- 环比计算是否正确
- 趋势判断（上升/下降/持平）是否准确
- 问题诊断是否有针对性

## 注意事项

1. **数据完整性**: 需确保30天数据完整，避免缺失影响分析
2. **环比基准**: 建议对比上月同期，考虑工作日差异
3. **目标设定**: 月度目标需合理，过高/过低都会影响分析价值
4. **异常标记**: 大促活动月需单独标注，避免正常月份对比失真
