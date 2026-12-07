---
name: da-amazon-sorftime-research
description: |
  Conduct in-depth Amazon category and product research using Sorftime data.
  Use when user mentions "product research", "category analysis", "Amazon market research",
  "supply-demand analysis", "Sorftime", or requests help with Amazon product selection and validation.
  中文触发：Sorftime 类目分析、Amazon 类目数据、市场容量、供需缺口、搜索量趋势、
  竞争度、头部卖家数据、类目 Top100 竞品打标、选品验证、品类深挖、
  Listing 全维度分析、差评 VOC 提炼、新品类市场进入分析、
  关键词研究、关键词分析、类目供需、类目研究、收纳类目分析。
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
    input_file:
      type: string
      minLength: 1
    output_file:
      type: string
      minLength: 1
    verbose:
      type: boolean
  required:
  - input_file
  - output_file
  - verbose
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
  - llm.openai-compatible
  risk_level: medium
  side_effects:
  - external_provider_request
  - local_file_write
  approval_required: true
  network_access: restricted
---

# Amazon Sorftime Research

Comprehensive Amazon category research and product selection analysis using Sorftime data.

## 适用场景

- 新品类市场进入分析
- Top100竞品逐个打标
- 市场容量判断
- Listing全维度分析
- 差评VOC提炼
- 关键词研究

## 使用方法

### 方式一：Sorftime数据（推荐，如可用）
1. 获取Sorftime类目数据
2. 提供Top100竞品信息
3. 获取深度分析报告

### 方式二：CSV导入（独立模式）
1. 准备标准格式CSV（见examples/sample-data.csv）
2. 或使用scripts/fetch-amazon-data.py获取数据
3. 上传CSV进行分析

### 方式三：Amazon SP-API直连
1. 配置SP-API凭证
2. 运行数据获取脚本
3. 自动分析

## 输入

- **Sorftime数据**: 类目导出文件
- **CSV数据**: 标准格式竞品数据（支持独立使用）
- **SP-API配置**: API凭证（可选）
- **目标类目**: BSR数据或类目名称

## 输出

- 类目分析报告
- 供需关系评估
- 竞品逐个分析
- 关键词挖掘
- 差评痛点汇总
- 市场机会识别

## 示例

### 输入
```
类目: 便携式蓝牙音箱
数据源: Sorftime
竞品数量: Top100
```

### 输出
```
## 类目深度分析

### 市场容量
- 月均销售额: $15M
- 头部集中度: CR5=45%
- 新品占比: 15%（友好度中等）

### 竞品打标分析
- 高评分竞品: 35个
- 低评分机会: 12个
- 差异化空间: [具体发现]

### VOC提炼
Top3痛点:
1. 续航不足（出现率32%）
2. 连接不稳定（18%）
3. 音质差（15%）

### 机会建议
针对续航痛点，推出30h+超长续航产品
```

## 注意事项

- **数据获取**: 支持Sorftime、CSV导入、SP-API等多种方式
- **CSV格式**: 见references/csv-format-guide.md
- **数据更新**: 频率影响分析准确性
- **季节性**: 注意波动因素

## 数据获取方式

| 方式 | 依赖 | 适用场景 |
|-----|------|---------|
| Sorftime | 需订阅 | 深度分析 |
| CSV导入 | 无 | 快速分析 |
| SP-API | 需API权限 | 自动化 |
| Keepa API | 需API Key | 性价比 |

见 `references/data-source-alternatives.md` 获取详细配置指南。

## 相关Skills

- [pp-product-research-matrix](./pp-product-research-matrix) - 选品矩阵分析
- [pp-jtbd-analyzer](./pp-jtbd-analyzer) - 需求验证

## When Not to Use

- 非Amazon平台选品
- 没有任何竞品数据来源时
