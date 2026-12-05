---
name: ecom-main-hub
description: |
  电商数据分析技能包主协调器。整合日报/周报、月度复盘、季度战略、大促分析、CSV处理等电商数据技能。
  使用当用户需要分析电商订单数据、生成经营报告、不确定调用哪个具体数据分析Skill时。
  不适用场景：单一明确分析需求（直接调用子Skill）、非电商数据分析。
  触发关键词：电商分析、订单CSV分析、经营复盘、数据报告、电商数据、数据分析技能包、电商主控、Skill路由、
  全面诊断、经营状况诊断、接手项目分析、能做哪些分析、订单数据全面分析
version: "2.0.0"
complexity: "standard"
compatibility:
  claude: { status: "native" }
  kimi: { status: "native" }
  cursor: { status: "native" }
  gpt: { status: "bridge" }
  minimax: { status: "bridge" }
source:
  github: "https://github.com/takechanman1228/claude-ecom"
  author: "takechanman1228"
ecommerce_domain:
  - 数据洞察
  - 销售运营
business_scenarios:
  - 电商数据整体分析
  - 多维度经营复盘
  - 数据分析工作流编排
input_requirements:
  - 订单CSV文件
  - 分析目标（日报/月报/季度/活动）
  - 对比基准数据（可选）
output_deliverables:
  - 数据分析方案
  - 子Skill调用建议
  - 整合分析报告
---

## 何时使用 / When to Use

- 需要分析电商订单数据但不确定调用哪个具体子Skill
- 需要生成经营报告（日报/月报/季度报告）
- 需要协调多个子Skill完成复杂分析任务
- 需要了解电商数据分析技能包的整体能力
- 需要选择合适的数据分析工具/流程

## 何时不该使用 / When Not to Use

- 单一明确的分析需求（直接调用具体子Skill，如 ecom-daily-report）
- 非电商数据分析（如社交媒体分析、财务分析）
- 仅需简单的数据查看，无需分析
- 已经明确知道需要哪个子Skill

## 简介

`ecom-main-hub` 是电商数据分析技能包的主协调器，负责统筹以下5个专业数据分析子Skill：

| Skill | 功能 | 适用场景 | 输入数据量 |
|-------|------|---------|-----------|
| [ecom-csv-processor](./ecom-csv-processor) | CSV数据预处理 | 数据清洗、字段映射、多平台合并 | 任意 |
| [ecom-daily-report](./ecom-daily-report) | 日报/周报生成 | 日常监控、晨会数据、异常预警 | 1-7天 |
| [ecom-monthly-review](./ecom-monthly-review) | 月度复盘分析 | 月度KPI、趋势分析、问题诊断 | 30天 |
| [ecom-quarterly-strategy](./ecom-quarterly-strategy) | 季度战略分析 | 季度总结、战略规划、年度对比 | 90天 |
| [ecom-promo-analysis](./ecom-promo-analysis) | 大促活动分析 | 活动复盘、ROI分析、促销优化 | 活动期 |

## 典型工作流

### 工作流1：日常数据监控
```
订单CSV → ecom-csv-processor(预处理) → ecom-daily-report(日报)
```

### 工作流2：月度经营复盘
```
30天CSV → ecom-csv-processor(预处理) → ecom-monthly-review(月报)
```

### 工作流3：大促活动复盘
```
活动期CSV → ecom-csv-processor(预处理) → ecom-promo-analysis(活动分析)
```

### 工作流4：季度战略会议
```
90天CSV → ecom-csv-processor(预处理) 
    → ecom-monthly-review(月报×3) 
    → ecom-quarterly-strategy(季度战略)
```

## 使用方式

### 方式一：直接调用子Skill
当需求明确时，直接调用具体子Skill：

```
# 生成日报
使用 ecom-daily-report: 昨日订单CSV

# 月度复盘
使用 ecom-monthly-review: 本月CSV + 上月数据

# 大促分析
使用 ecom-promo-analysis: 活动期CSV + 成本数据
```

### 方式二：协调器智能路由
当需求不明确或需要多Skill协作时，通过主协调器：

```
我需要分析最近一个月的销售数据
→ 协调器分析需求
→ 建议调用 ecom-csv-processor + ecom-monthly-review
→ 输出整合方案
```

## 子Skill选择指南

| 你的需求 | 推荐Skill | 数据要求 |
|---------|----------|---------|
| 看昨天的销售情况 | ecom-daily-report | 1-2天CSV |
| 本周销售汇总 | ecom-daily-report | 7天CSV |
| 这个月卖得怎么样 | ecom-monthly-review | 30天CSV |
| 季度总结汇报 | ecom-quarterly-strategy | 90天CSV |
| 双11活动效果 | ecom-promo-analysis | 活动期CSV |
| 原始数据有问题 | ecom-csv-processor | 原始CSV |
| 多平台数据合并 | ecom-csv-processor | 多平台CSV |

## 测试与验证

### 协调器功能测试
```
1. 输入模糊需求 → 检查是否正确推荐子Skill
2. 输入明确需求 → 检查是否正确路由到对应子Skill
3. 输入多步骤需求 → 检查是否正确编排工作流
```

### 预期输出验证
- 子Skill推荐是否准确
- 工作流编排是否合理
- 输出格式是否统一

## 注意事项

1. **数据预处理**: 建议所有分析前先通过 ecom-csv-processor 处理，确保数据质量
2. **数据连续性**: 时间跨度较大的分析需确保数据连续无断档
3. **隐私保护**: 涉及客户信息的订单数据需做好脱敏处理
4. **对比基准**: 趋势分析建议提供对比基准数据，增强分析价值
