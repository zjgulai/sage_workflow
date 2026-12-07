---
name: pp-product-research-matrix
description: |
  Create and analyze product selection matrices for data-driven product decisions.
  Use when user mentions "product selection", "market matrix", "opportunity analysis",
  "demand-supply analysis", or requests help with systematic product research and evaluation.
  中文触发：选品矩阵、多维度打分、候选品类优先级、需求/竞争/利润/风险评分、
  选品决策、市场机会对比、产品选型排序、新品开发方向探索、
  供需分析、多品类机会对比、差异化定位分析。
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
    config:
      type: object
      additionalProperties: true
    input:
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
  risk_level: low
  side_effects:
  - local_file_write
  approval_required: true
  network_access: denied
---

# Product Research Matrix

Systematic product selection analysis using multi-dimensional evaluation matrices.

## 适用场景

- 新品开发方向探索
- 市场供需分析
- 多品类机会对比
- 选品决策支撑
- 差异化定位分析

## 使用方法

1. 定义分析维度（需求/竞争/利润/风险）
2. 输入候选产品/品类数据
3. 生成选品矩阵
4. 获取优先级排序

## 输入

- 候选品类列表
- 市场数据（需求/供给/竞争）
- 评估权重偏好
- 目标市场参数

## 输出

- 选品方向报告
- 多维度评分矩阵
- 风险收益分析
- 优先级排序
- 执行建议

## 示例

### 输入
```
候选品类: 
- 便携式蓝牙音箱
- 智能手表
- 无线充电器

评估维度: 需求热度, 竞争强度, 利润率, 进入门槛
```

### 输出
```
## 选品矩阵分析

### 综合评分排名
1. 便携式蓝牙音箱: 8.2/10
   - 需求: 9/10 (高搜索量, 稳定需求)
   - 竞争: 7/10 (中等竞争, 有差异化空间)
   - 利润: 8/10 (合理毛利空间)
   - 门槛: 8/10 (供应链成熟)

2. 无线充电器: 7.5/10
3. 智能手表: 6.8/10

### 建议
优先进入: 便携式蓝牙音箱
差异化方向: 长续航+防水
```

## 注意事项

- 数据质量决定分析准确性
- 需定期更新市场数据
- 结合定性判断使用

## 相关Skills

- [da-amazon-sorftime-research](./da-amazon-sorftime-research) - 数据深化
- [pp-jtbd-analyzer](./pp-jtbd-analyzer) - 需求验证
- [pp-competitor-intelligence](./pp-competitor-intelligence) - 竞争情报

## When Not to Use

- 单一产品深度分析（使用amazon-sorftime-research）
- 已有明确选品方向
