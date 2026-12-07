---
name: ecom-promo-analysis
description: |
  电商大促活动效果分析。输入活动期订单CSV，输出活动效果评估、ROI分析、流量转化分析、优化建议。
  使用当用户需要评估大促活动效果、分析活动ROI、优化促销策略时。
  不适用场景：日常销售分析（无活动标记）、非促销期数据、缺少成本数据无法计算ROI。
  触发关键词：大促分析、活动复盘、ROI分析、促销效果、活动数据、双11分析、618复盘、活动效果评估、促销ROI、大促复盘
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
  - ecom-csv-processor
  - ecom-monthly-review
source:
  github: "https://github.com/takechanman1228/claude-ecom"
  author: "takechanman1228"
ecommerce_domain:
  - 数据洞察
  - 活动运营
business_scenarios:
  - 大促活动复盘
  - 双11/618效果分析
  - 秒杀活动评估
  - 促销策略优化
input_requirements:
  - 活动期订单CSV（含活动标记）
  - 活动前同期数据（对比基准）
  - 活动投入成本数据
  - 活动目标设定
output_deliverables:
  - 活动效果评估报告
  - ROI计算与分析
  - 流量与转化分析
  - 活动优化建议
input_schema:
  $schema: https://json-schema.org/draft/2020-12/schema
  type: object
  additionalProperties: true
  properties:
    df:
      type: string
      minLength: 1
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

- 需要评估大促活动效果（双11、618、38女王节等）
- 分析活动ROI和投入产出比
- 优化促销策略和资源配置
- 分析流量来源和转化漏斗
- 对比预热期/爆发期/返场期的表现
- 准备活动复盘报告

## 何时不该使用 / When Not to Use

- 日常销售分析（无活动标记，请使用 ecom-daily-report）
- 非促销期数据（请使用 ecom-monthly-review）
- 缺少成本数据无法计算ROI
- 仅需简单统计，无需深度ROI分析
- 非电商大促活动（如线下促销、B2B活动）

## 核心功能

### 活动效果评估
- 销售额达成情况
- 订单量增长分析
- 客单价变化分析
- 新客获取数量
- 老客复购激活

### ROI深度分析
- 投入产出比计算
- 流量成本分析
- 促销折扣成本
- 物流/客服成本估算
- 净利润估算

### 流量转化分析
- 流量来源分布
- 各渠道转化率
- 活动页面转化漏斗
- 加购/下单/支付转化率

### 时段与节奏分析
- 预热期/爆发期/返场期对比
- 每日时段销售分布
- 库存周转分析
- 峰值承载能力评估

## 使用方法

```
# 活动效果评估
提供活动期CSV + 活动前数据 → 输出活动复盘报告

# ROI分析
提供CSV + 投入成本 → 输出ROI分析报告

# 活动优化
提供本次+历次活动数据 → 输出优化建议
```

## 输出示例

**大促活动复盘报告结构**:
```
🎉 2026年38女王节 活动复盘报告
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

【活动概览】
活动时间: 2026-03-01 至 2026-03-08
销售额: ¥5,680,000 (目标: ¥5,000,000) - 达成率 113.6%
订单量: 12,800单 (目标: 10,000单) - 达成率 128%
新客数: 3,420人
老客复购: 2,150人

【效果评估】
vs 活动前一周:
- 销售额增长: +280%
- 订单量增长: +320%
- 客单价变化: -9.5% (促销折扣影响)
- 转化率提升: +1.8pp

【ROI分析】
投入成本:
- 广告投放: ¥680,000
- 促销折扣: ¥852,000
- 物流补贴: ¥128,000
总投入: ¥1,660,000

ROI计算:
- 活动增量收入: ¥4,200,000
- ROI: 2.53 (投入1元，回报2.53元)
- 净利润估算: ¥2,540,000

【时段分析】
预热期(3/1-3/3): 销售额 ¥680,000 (12%)
爆发期(3/4-3/6): 销售额 ¥4,200,000 (74%) ⭐
返场期(3/7-3/8): 销售额 ¥800,000 (14%)

峰值时刻: 3月5日 20:00-22:00，单小时 ¥320,000

【优化建议】
✅ 成功因素:
- 预热期蓄客充分，爆发期转化率高
- 限时秒杀策略有效，制造紧迫感

⚠️ 改进空间:
1. 返场期流量不足，建议延长1天并加大推送
2. 部分SKU过早售罄，建议增加20%备货
3. 客服响应在峰值时段延迟，建议增加临时客服

【下次活动建议】
- 目标设定: 基于本次表现，下次可设定+20%目标
- 节奏优化: 延长返场期至3天，分散物流压力
- 库存策略: 爆款SKU增加备货，设置分时段释放
```

## 测试与验证

### 基本功能测试
```
1. 提供活动期CSV + 活动前数据 → 检查效果评估是否准确
2. 提供完整成本数据 → 检查ROI计算是否正确
3. 提供多时段数据 → 检查时段分析是否到位
```

### 预期输出验证
- 活动目标达成率是否准确计算
- ROI计算是否包含所有成本项
- 时段分析（预热/爆发/返场）是否合理
- 优化建议是否有针对性

## 注意事项

1. **数据标记**: CSV需包含活动标记字段（是否为活动订单）
2. **对比基准**: 建议对比活动前同期数据，避免季节性影响
3. **成本完整**: ROI计算需包含所有成本（广告、折扣、物流等）
4. **活动类型**: 不同类型活动（双11/618/日常促销）分析重点不同
