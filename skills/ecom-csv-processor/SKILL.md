---
name: ecom-csv-processor
description: |
  电商订单CSV数据预处理。字段映射、数据清洗、格式标准化、异常检测，为下游分析准备干净数据。
  使用当用户需要处理原始订单CSV、字段映射转换、数据清洗标准化时。
  不适用场景：非电商订单数据、非CSV格式文件、实时数据流处理。
  触发关键词：CSV处理、数据清洗、字段映射、数据标准化、订单预处理、订单数据清洗、淘宝CSV处理、京东数据导入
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
  - ecom-monthly-review
  - ecom-promo-analysis
source:
  github: "https://github.com/takechanman1228/claude-ecom"
  author: "takechanman1228"
ecommerce_domain:
  - 数据洞察
  - 数据处理
business_scenarios:
  - 订单CSV预处理
  - 字段映射转换
  - 数据清洗去重
  - 多平台数据合并
input_requirements:
  - 原始订单CSV文件
  - 字段映射说明
  - 平台类型（淘宝/京东/拼多多/自建站等）
output_deliverables:
  - 标准化后的CSV
  - 数据质量报告
  - 异常数据清单
  - 字段映射文档
input_schema:
  $schema: https://json-schema.org/draft/2020-12/schema
  type: object
  additionalProperties: true
  anyOf:
  - required:
    - input_path
  - required:
    - file_path
  properties:
    input_path:
      type: string
      minLength: 1
    file_path:
      type: string
      minLength: 1
    output_path:
      type: string
      minLength: 1
    platform:
      type: string
      minLength: 1
    field_map:
      type: object
      additionalProperties: true
    encoding:
      type: string
      minLength: 1
    dedup_key:
      type: string
      minLength: 1
    remove_duplicates:
      type: boolean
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

- 处理原始电商订单CSV文件，需要标准化字段格式
- 合并多个平台（淘宝/京东/拼多多等）的订单数据
- 清洗数据：去重、检测异常值、处理缺失值
- 为下游分析（日报/月报/活动分析）准备干净数据

## 何时不该使用 / When Not to Use

- 非电商订单类CSV（如库存数据、商品信息表）
- 非CSV格式文件（Excel、JSON等）
- 需要实时处理的数据流场景
- 仅需简单查看数据，无需清洗处理

## 核心功能

### 字段映射与标准化
- 自动识别常见平台字段格式
- 字段名映射转换（自定义→标准）
- 数据类型标准化（日期、金额、数量）
- 必填字段完整性检查

### 数据清洗
- 重复订单检测与处理
- 异常值识别（负数金额、超大订单等）
- 缺失值处理建议
- 测试订单过滤

### 多平台合并
- 支持淘宝/京东/拼多多/抖音/自建站格式
- 多平台数据字段对齐
- 统一标准输出格式
- 平台来源标记

### 数据质量报告
- 总记录数统计
- 有效/无效数据比例
- 各字段缺失率
- 异常数据清单

## 标准字段规范

```
标准输出字段:
- order_id: 订单号（字符串）
- order_date: 订单日期（YYYY-MM-DD）
- order_time: 订单时间（HH:MM:SS，可选）
- amount: 订单金额（数值）
- sku_id: SKU编号（字符串）
- sku_name: SKU名称（字符串）
- quantity: 数量（整数）
- customer_id: 客户ID（字符串，可选）
- province: 省份（字符串，可选）
- city: 城市（字符串，可选）
- platform: 平台来源（字符串，可选）
- is_promo: 是否活动订单（0/1，可选）
```

## 使用方法

```
# 单平台处理
提供原始CSV + 平台类型 → 输出标准化CSV

# 字段映射
提供CSV + 字段映射说明 → 输出标准格式CSV

# 多平台合并
提供多个平台CSV → 输出合并后标准化CSV

# 数据质量检查
提供CSV → 输出数据质量报告
```

## 输出示例

**数据质量报告**:
```
📋 数据质量报告
━━━━━━━━━━━━━━━━━━━━━

【基本信息】
文件名: orders_202603.csv
平台: 淘宝
总记录数: 12,450
处理时间: 2026-04-08 10:30

【字段映射】
原始字段 → 标准字段
━━━━━━━━━━━━━━━━━━━━━
订单编号 → order_id ✓
付款时间 → order_date ✓
实付金额 → amount ✓
商品编码 → sku_id ✓
购买数量 → quantity ✓
买家会员名 → customer_id ✓

【数据质量】
✅ 有效记录: 12,340 (99.1%)
⚠️  重复订单: 45 (已自动去重)
❌ 异常记录: 65 (0.5%)
   - 负金额: 3
   - 超大金额(>10万): 12
   - 缺失金额: 50

【缺失统计】
- customer_id: 2.3% 缺失
- province: 5.1% 缺失
- city: 8.7% 缺失

【建议】
1. 65条异常记录建议人工复核
2. 客户信息缺失较多，建议完善数据收集
3. 重复订单可能由系统重复推送导致
```

## 测试与验证

### 基本功能测试
```
1. 提供淘宝订单CSV → 检查字段映射是否正确
2. 提供多平台CSV → 检查合并后格式是否统一
3. 包含异常数据的CSV → 检查异常检测是否准确
```

### 预期输出验证
- 标准字段是否完整（order_id, order_date, amount等）
- 数据质量报告是否生成
- 异常数据清单是否准确

## 注意事项

1. **数据备份**: 处理前建议备份原始CSV文件
2. **字符编码**: 支持UTF-8和GBK编码自动检测
3. **隐私脱敏**: 输出文件建议脱敏处理，移除敏感客户信息
4. **日期格式**: 支持多种日期格式自动识别
