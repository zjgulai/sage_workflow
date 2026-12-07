---
name: pp-jtbd-analyzer
description: |
  用 Jobs-to-be-Done 框架分析用户任务、购买动机、痛点和产品机会。本技能用于真实评价、
  访谈、VOC、竞品数据，也可在早期选品阶段做 AI persona / concept-test 假设生成。
  当用户提及 "customer needs"、"job to be done"、"user research"、"concept test"、
  "AI persona"、"选品概念测试"、"痛点聚类" 或需要理解用户为什么购买时使用。
version: "1.0.1"
complexity: "complex"
compatibility:
  claude: { status: "native" }
  kimi: { status: "native" }
  cursor: { status: "native" }
  gpt: { status: "bridge" }
  minimax: { status: "bridge" }
source_signals:
  - core_skills_library/跨境电商AI skills 日报20260602.md: claude-persona value extraction
input_schema:
  $schema: https://json-schema.org/draft/2020-12/schema
  type: object
  additionalProperties: true
  properties:
    reviews:
      type: array
      items:
        type: object
  required:
  - reviews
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

# JTBD Analyzer

用 JTBD 框架分析用户需求、购买动机、替代方案和产品机会。

原则：真实用户数据优先。AI persona 和虚拟概念测试只能作为低成本假设生成，不得包装成真实调研证据。

## 适用场景

- 用户需求深度分析
- 购买动机研究
- 产品功能优先级
- 差异化定位
- 新品概念验证
- 早期选品概念对比
- AI persona 模拟访谈后的假设整理

## 使用方法

1. 输入产品类别和目标用户
2. 提供评价/访谈/调研数据
3. 可选：定义 3-5 个产品概念进行概念测试
4. 获取 JTBD 分析报告、机会矩阵和验证计划

## AI Persona / Concept Test 模式

在缺少真实访谈资源时，允许生成虚拟 persona 进行概念压力测试，但必须满足：

- 明确标注 `[推测]`，不能写成用户事实。
- persona 必须基于已知市场、评论、竞品或渠道数据，而不是凭空设定。
- 输出必须包含需要真实验证的问题清单。
- 概念排序只能作为下一步调研优先级，不作为最终产品决策。

## 输入

- 产品类别
- 用户评价数据
- 用户访谈记录（可选）
- 竞品对比数据
- 产品概念列表（可选）
- 目标地区、渠道和价格带（可选）

## 输出

- 用户任务清单（Jobs）
- 痛点与收益分析
- 情境触发因素
- 竞争替代方案
- 产品机会点
- 概念测试假设矩阵
- RICE / 影响-信心优先级
- 真实验证计划

## 示例

### 输入
```
产品: 便携式蓝牙音箱
数据来源: 1000条用户评价
```

### 输出
```
## JTBD分析报告

### 核心任务 (Jobs)
1. 在户外活动中享受音乐
2. 旅途中轻便携带音响
3. 聚会时分享音乐
4. 运动时获得节奏激励

### 痛点分析
- 功能型: 续航不足、连接不稳定
- 情感型: 担心音质不够好、怕打扰他人
- 社会型: 想在朋友面前展示品味

### 产品机会
1. 超长续航版本 (针对户外场景)
2. 双音箱互联功能 (针对聚会场景)
3. 运动专用便携设计
```

## 输出分层

| 层级 | 内容 | 证据要求 |
|---|---|---|
| Fact | 已出现的评价、访谈、销售或竞品证据 | 必须引用来源 |
| Inference | 基于多条事实推导的用户任务或痛点 | 说明推理链 |
| Hypothesis | AI persona 或概念测试生成的机会 | 标注待验证 |
| Validation | 下一步用户访谈、问卷、A/B 或小样测试 | 给出指标 |

## 注意事项

- 需真实用户数据支撑
- JTBD侧重"为什么"而非"是什么"
- 结合定量和定性分析
- 不把虚拟用户访谈当作真实用户反馈

## 相关Skills

- [da-voc-sentiment-analyzer](./da-voc-sentiment-analyzer) - 评价数据源
- [pp-product-research-matrix](./pp-product-research-matrix) - 选品方向
- [so-amazon-listing-optimizer](./so-amazon-listing-optimizer) - 卖点提炼

## When Not to Use

- 纯数据趋势分析（使用claude-ecom）
- 需要快速答案时（JTBD需要深度分析）
- 已有明确 PRD 只需要写作润色时
