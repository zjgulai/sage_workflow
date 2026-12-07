---
name: scm-inventory-forecaster
description: |
  库存预测专家：需求预测、安全库存计算、大促备货规划。基于历史销量趋势、季节性波动进行智能预测。
  使用当用户需要进行库存预测、计算安全库存、制定补货计划或大促备货规划时。
  触发关键词：库存预测、安全库存、补货计划、备货规划、需求预测、库存预警、
  库存周转、周转天数、积压库存、滞销 SKU、库存分析、清仓建议、补货测算
version: "1.0.0"
complexity: "standard"
compatibility:
  claude: { status: "native" }
  kimi: { status: "native" }
  cursor: { status: "native" }
  gpt: { status: "bridge" }
  minimax: { status: "bridge", notes: "中文优化可用" }
parent_skill: scm-main-hub
related_skills:
  - scm-supplier-evaluator
  - scm-logistics-optimizer
source:
  github: "https://github.com/jnMetaCode/agency-agents-zh"
  author: "jnMetaCode"
ecommerce_domain:
  - 供应链管理
  - 库存管理
business_scenarios:
  - 日常补货决策
  - 安全库存设定
  - 618/双11大促备货
  - 季节性库存规划
  - 滞销品预警
input_requirements:
  - 历史订单/销售数据
  - 当前库存水平
  - 补货周期（Lead Time）
  - 促销计划（如有）
output_deliverables:
  - 需求预测报告
  - 补货建议清单
  - 安全库存建议
  - 库存健康度评分
  - 风险预警
input_schema:
  $schema: https://json-schema.org/draft/2020-12/schema
  type: object
  additionalProperties: true
  properties:
    history:
      type: array
      items:
        type: object
    lead_time:
      type: number
    service_level:
      type: number
  required:
  - history
  - lead_time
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

## 核心功能

### 需求预测
- 历史销量趋势分析（移动平均、指数平滑）
- 季节性波动识别（同比/环比分析）
- 促销影响建模
- 多SKU协同预测

### 安全库存计算
- 基于需求波动的安全库存公式
- 服务水平目标设定（95%/99%）
- 补货周期（Lead Time）考量
- 动态安全库存调整

### 补货决策支持
- 再订货点（ROP）计算
- 经济订货量（EOQ）建议
- 补货时点提醒
- 紧急补货预警

### 大促备货规划
- 618/双11历史数据参考
- 促销倍数法备货
- 预售数据整合
- 分阶段备货策略

## 使用方法

```
# 日常补货建议
提供：历史30天销售数据 + 当前库存 + 补货周期
输出：补货建议清单 + 安全库存建议

# 大促备货规划
提供：历史大促数据 + 本次促销计划 + 目标销售额
输出：分SKU备货建议 + 分阶段到货计划

# 库存健康诊断
提供：全量SKU库存数据 + 近期销售数据
输出：库存健康度评分 + 滞销预警 + 优化建议
```

## 输出示例

**补货建议报告**:
```
📦 库存预测与补货建议
━━━━━━━━━━━━━━━━━━━━━━━━━━━

【分析周期】2026-03-01 至 2026-03-31
【预测周期】2026-04-01 至 2026-04-30

【核心指标】
- 预测月销量: 12,450件
- 预测日均销量: 415件/天
- 需求波动系数: 1.25

【安全库存建议】
- 建议安全库存: 1,250件（3天覆盖）
- 服务水平: 95%
- 补货周期: 7天

【补货建议】
SKU-A123:
- 当前库存: 850件
- 再订货点: 1,500件
- 建议补货量: 3,200件
- 建议订货日期: 2026-04-05（预计4/12到货）
- 优先级: 🔴 高（库存不足5天）

SKU-B456:
- 当前库存: 2,100件
- 再订货点: 1,800件
- 状态: ✅ 库存健康
- 下次关注: 2026-04-15

【风险预警】
⚠️ SKU-C789: 连续7天零销售，建议清仓处理
⚠️ 整体库存周转天数: 28天（建议目标: 21天）

【大促备货建议（618）】
基于去年同期数据（+35%增长）:
- 建议总备货量: 45,000件
- 分批次到货: 5/15(30%) → 5/25(50%) → 6/5(20%)
```

## 注意事项

1. **数据质量**: 预测准确性依赖历史数据完整性，异常值需提前清洗
2. **预测局限**: 基于历史数据，突发事件（疫情、竞品动作）需人工调整
3. **动态调整**: 建议每周回顾预测准确性，动态调整模型参数
4. **协作流程**: 补货决策需与采购、物流团队协同确认
