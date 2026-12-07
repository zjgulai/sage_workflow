---
name: ecom-daily-report
description: |
  电商日报/周报自动生成。输入1-7天订单CSV，输出日常经营报告、异常预警、关键指标追踪。
  使用当用户需要生成每日/每周经营报告、监控日常销售异常、追踪关键运营指标时。
  不适用场景：超过7天的数据、月度/季度复盘、非电商销售数据。
  触发关键词：电商日报、周报生成、日常复盘、销售监控、经营日报、每日销售报告、周度经营复盘、晨会数据、销售异常预警、
  昨天/昨日订单数据、日销售额环比、订单明细日报、今日经营数据
version: "1.1.0"
complexity: "minimal"
compatibility:
  claude: { status: "native" }
  kimi: { status: "native" }
  cursor: { status: "native" }
  gpt: { status: "bridge" }
  minimax: { status: "bridge" }
parent_skill: ecom-main-hub
related_skills:
  - ecom-csv-processor
  - ecom-monthly-review
source:
  github: "https://github.com/takechanman1228/claude-ecom"
  author: "takechanman1228"
ecommerce_domain:
  - 数据洞察
  - 日常运营
business_scenarios:
  - 每日销售报告
  - 周度经营复盘
  - 异常数据预警
  - 运营晨会数据
input_requirements:
  - 1-7天订单CSV文件
  - 标准字段：订单号、日期、金额、SKU、数量
output_deliverables:
  - 日报/周报文本报告
  - 关键指标摘要
  - 异常预警提示
  - 环比数据对比
input_schema:
  $schema: https://json-schema.org/draft/2020-12/schema
  type: object
  additionalProperties: true
  properties:
    df:
      type: string
      minLength: 1
    top_n:
      type: integer
  required:
  - df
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

- 需要生成每日/每周电商经营报告
- 监控日常销售异常波动（销售额、订单量、客单价）
- 追踪关键运营指标（转化率、TOP SKU等）
- 准备运营晨会数据
- 对比昨日/上周同期数据

## 何时不该使用 / When Not to Use

- 数据时间跨度超过7天（请使用 ecom-monthly-review）
- 需要进行月度/季度复盘（请使用 ecom-monthly-review 或 ecom-quarterly-strategy）
- 非电商销售数据（如线下门店、B2B订单）
- 仅需查看原始数据，无需分析报告
- 实时数据监控场景

## 核心功能

### 日报生成
- 当日销售额、订单量、客单价
- 与昨日对比（环比）
- 时段销售分布
- TOP SKU排行

### 周报汇总
- 周度核心指标汇总
- 日趋势分析
- 周同比/环比对比
- 月度目标完成进度

### 异常预警
- 销售额异常波动（>20%）
- 订单量异常变化
- 客单价异常波动
- 零销售SKU提醒

## 使用方法

```
# 生成日报
提供昨日订单CSV → 输出日报报告

# 生成周报
提供本周7天订单CSV → 输出周报报告

# 异常监控
提供CSV + 设定阈值 → 输出异常预警
```

## 输出示例

**日报摘要模板**:
```
📊 2026-04-08 经营日报
━━━━━━━━━━━━━━━━━━━━━
销售额: ¥128,450 (↑12.5% vs 昨日)
订单量: 342单 (↑8.2%)
客单价: ¥375.6 (↑3.9%)
转化率: 3.2% (持平)

⚠️ 异常提醒:
- 18:00-20:00时段销售额下降35%
- SKU-1234 库存预警（仅剩5件）

📈 TOP 3 SKU:
1. SKU-A123: ¥23,400 (18单)
2. SKU-B456: ¥18,900 (15单)
3. SKU-C789: ¥15,600 (12单)
```

## 测试与验证

### 基本功能测试
```
1. 提供1天订单CSV → 检查日报格式是否正确
2. 提供7天订单CSV → 检查周报汇总是否准确
3. 提供异常数据 → 检查异常预警是否触发
```

### 预期输出验证
- 核心指标是否完整（销售额、订单量、客单价）
- 环比计算是否正确
- 异常预警阈值是否合理
- TOP SKU排行是否准确

## 注意事项

1. **数据时效**: 日报建议每日上午生成（基于前一日数据）
2. **阈值设定**: 异常预警阈值可根据业务特点调整
3. **字段要求**: CSV需包含标准电商字段
4. **隐私保护**: 涉及客户信息需脱敏处理
