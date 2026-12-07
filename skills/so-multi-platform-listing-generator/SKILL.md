---
name: so-multi-platform-listing-generator
description: |
  Generate optimized product listings for multiple e-commerce platforms from a single source.
  Use when user mentions "cross-platform listing", "generate listings for Amazon and Shopify",
  "multi-channel listing", or requests help with adapting product content for different platforms.
  中文触发：多平台 listing 生成、跨平台 listing、一份产品资料多平台上架、
  Etsy+Amazon+Shopify/eBay/独立站 listing 适配、多平台铺货、Listing 跨平台适配、
  品牌一致性维护、新品全渠道发布。单平台 listing 优化 → so-amazon-listing-optimizer。
version: "1.0.0"
complexity: "standard"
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
    platform:
      type: string
      minLength: 1
  required:
  - platform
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

# Multi-Platform Listing Generator

Generate platform-optimized product listings for Amazon, Shopify, eBay, Walmart, and more from a single product description.

## 适用场景

- 多平台铺货上架
- Listing内容跨平台适配
- 品牌一致性维护
- 新品全渠道发布

## 使用方法

1. 提供产品核心信息
2. 选择目标平台
3. 获取各平台优化版本

## 输入

- 产品名称和描述
- 产品图片和规格
- 目标平台列表
- 品牌调性要求

## 输出

- Amazon优化版（标题、卖点、描述）
- Shopify优化版（产品页文案）
- eBay优化版
- 其他平台适配版

## 示例

### 输入
```
产品: 便携式蓝牙音箱
核心卖点: 360°环绕音效、IPX7防水、20小时续航
目标平台: Amazon, Shopify, eBay
```

### 输出
```
## Amazon版
标题: Portable Bluetooth Speaker, 360° Surround Sound, IPX7 Waterproof, 20H Playtime...

## Shopify版
[适合长文案的产品页内容]

## eBay版
[符合eBay规范的标题和描述]
```

## 注意事项

- 各平台字符限制不同
- SEO关键词需平台差异化
- 图片要求按平台规范

## 相关Skills

- [so-amazon-listing-optimizer](./so-amazon-listing-optimizer) - Amazon专项优化
- [bm-marketing-content-suite](./bm-marketing-content-suite) - 营销内容生成

## When Not to Use

- 单一平台优化（使用对应平台的专用Skill）
