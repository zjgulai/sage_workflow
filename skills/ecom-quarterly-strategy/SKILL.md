---
name: ecom-quarterly-strategy
description: |
  电商季度战略分析。输入90天订单CSV，输出季度经营复盘、战略建议、年度对比、长期趋势洞察。
  使用当用户需要进行季度经营总结、制定下季度战略、年度规划复盘时。
  不适用场景：少于30天的数据、仅需简单统计、非战略规划场景。
  触发关键词：季度复盘、战略分析、季度总结、年度对比、长期趋势、季度经营复盘、季度战略报告、年度规划、季度KPI、战略建议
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
  - ecom-monthly-review
  - ecom-promo-analysis
  - ecom-csv-processor
source:
  github: "https://github.com/takechanman1228/claude-ecom"
  author: "takechanman1228"
ecommerce_domain:
  - 数据洞察
  - 战略规划
business_scenarios:
  - 季度经营复盘
  - 战略规划会议
  - 年度目标中期评估
  - 投资人/管理层汇报
input_requirements:
  - 90天订单CSV文件
  - 上季度同期数据
  - 年度目标设定
  - 季度经营计划
output_deliverables:
  - 季度经营复盘报告
  - 战略建议与行动计划
  - 年度目标完成预测
  - 下季度策略建议
input_schema:
  $schema: https://json-schema.org/draft/2020-12/schema
  type: object
  additionalProperties: true
  properties:
    monthly_kpis:
      type: array
      items:
        type: object
  required:
  - monthly_kpis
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

- 需要进行季度电商经营总结和复盘
- 制定下季度战略规划
- 年度规划中期评估和调整
- 分析季度销售趋势和增长驱动因素
- 预测全年目标完成情况
- 准备投资人/管理层季度汇报

## 何时不该使用 / When Not to Use

- 数据时间跨度少于30天（请使用 ecom-daily-report 或 ecom-monthly-review）
- 仅需简单统计数据，无需战略分析
- 非战略规划场景（如日常运营决策）
- 缺少年度目标设定，无法进行对标分析
- 非电商业务数据

## 核心功能

### 季度全景分析
- 季度核心指标达成情况
- 三个月趋势对比
- 季度vs季度对比
- 年度目标完成进度

### 战略洞察
- 业务增长驱动因素分析
- 市场机会识别
- 风险预警与应对
- 竞争态势分析（需外部数据）

### 年度对比
- 同季度去年同期对比
- 年度累计完成情况
- 全年目标达成预测
- 关键里程碑回顾

### 策略建议
- 下季度目标设定建议
- 资源分配建议
- 产品/运营策略建议
- 关键行动项

## 使用方法

```
# 季度复盘
提供本季度90天CSV → 输出季度复盘报告

# 战略规划
提供本季度 + 上季度数据 + 年度目标 → 输出战略建议

# 年度预测
提供前三季度数据 → 输出全年预测与建议
```

## 输出示例

**季度战略报告结构**:
```
📊 2026年Q1 经营复盘与战略报告
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

【季度概览】
销售额: ¥11,568,000 (目标: ¥12,000,000) - 达成率 96.4%
同比增长: +23.5% (vs Q1 2025)
环比增长: +8.2% (vs Q4 2025)

【三个月趋势】
1月: ¥3,500,000 (基准月)
2月: ¥3,856,000 (+10.2%，春节后复苏)
3月: ¥4,212,000 (+9.2%，持续增长)
趋势判断: 稳步上升，增速略有放缓

【年度进度】
年度目标: ¥50,000,000
Q1完成: ¥11,568,000 (23.1%)
进度评估: 略滞后于时间进度(25%)，需加速
预测全年: ¥48,500,000 (缺口 ¥1,500,000)

【战略洞察】
✅ 增长驱动:
- 新客获取成本下降15%，投放效率提升
- 客单价增长5.2%，产品升级策略见效

⚠️ 风险预警:
- 老客复购率下降3%，需加强留存
- 2款核心SKU面临供应链风险

【Q2策略建议】
1. 目标设定: Q2冲刺 ¥13,000,000 (+12% QoQ)
2. 重点举措:
   - 启动会员体系升级，提升复购率
   - 拓展2个新渠道，分散流量风险
   - 备货核心SKU，避免缺货损失
3. 资源投入: 营销预算增加20%，重点投放Q2
```

## 测试与验证

### 基本功能测试
```
1. 提供90天订单CSV → 检查季度分析是否完整
2. 提供上季度数据 → 检查环比对比是否准确
3. 提供年度目标 → 检查完成预测是否合理
```

### 预期输出验证
- 季度核心指标是否完整
- 三个月趋势分析是否准确
- 年度目标完成预测是否合理
- 战略建议是否有针对性和可执行性

## 注意事项

1. **数据跨度**: 需确保90天连续数据，中间不能有断档
2. **季节因素**: Q1含春节、Q4含双11等大促，对比时需考虑
3. **外部因素**: 市场变化、竞争动作等外部因素需在分析中注明
4. **战略高度**: 建议与业务负责人共同审阅，确保策略可执行
