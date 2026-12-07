---
name: cross-border-product-selection
description: |
  This skill should be used when the user needs SKU-level cross-border e-commerce product data extraction or validation from public/authorized product detail pages, especially Amazon ASIN lists, category pages, ranking pages, variants, image URLs, prices, ratings, reviews, and JSON/CSV outputs.
  中文触发：ASIN 列表数据提取、商品页数据抓取、价格/评分/评论数/图片链接提取、
  JSON/CSV 导出、SKU 页面数据校验、跨境商品数据提取、listing 字段提取。
  Do not use for generic scraping PRDs, Sorftime/CSV analysis, or market strategy without page-level extraction.
version: "0.1.0"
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
  required:
  - asin_list
  properties:
    asin_list:
      type: array
      minItems: 1
      items:
        type: string
        minLength: 1
    config:
      type: object
      additionalProperties: true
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

# Cross-Border Product Selection

## 单一职责

本 Skill 只负责把公开或用户授权的跨境电商商品页面转化为 SKU 级结构化数据，并用硬校验保证数据可用于选品分析。

它不负责泛化网页采集 PRD、Sorftime/CSV 二次分析、市场进入裁决、绕过风控、规避登录权限或违反平台条款的数据获取。

## 使用边界

适用于：

- Amazon ASIN list、category page、ranking page 的 SKU 级商品采集。
- 公开或用户授权的非 Amazon 商品 detail page SKU 级采集。
- 详情页优先的数据补全，不能只依赖 listing page。
- 变体、价格、图片、rating、reviews、selling points、specs 的结构化。
- 输出 JSON 和 SKU-expanded CSV。
- 检查空字段、SKU 数量、图片链接有效性和字段一致性。

不适用于：

- 只设计采集字段，不执行 SKU 级验证：使用 `data-web-scrapy-designer`。
- 已有 Sorftime、SP-API 或 CSV 数据的类目分析：使用 `da-amazon-sorftime-research`。
- 产品/品类评分排序：使用 `pp-product-research-matrix`。
- 市场进入 Go/No-Go：使用 `cbec-market-viability-auditor`。

## 硬原则

- Detail page first：listing page 只能用于发现 ASIN，不能作为最终数据源。
- SKU-level granularity：每个 SKU variant 必须独立成行。
- Real data only：不得使用 mock、placeholder 或推断值填充必填字段。
- Hard validation gates：任一关键校验失败必须停止并报告缺口。
- Safe acquisition：只处理公开或授权数据，不绕过登录、验证码、风控或平台限制。

## 工作流

1. 判断输入类型：keyword search、category/ranking page、explicit ASIN list、explicit detail page URL。
2. 从入口页提取候选 ASIN 或 platform product id，并记录来源 URL。
3. 逐个进入 detail page，提取详情页字段。
4. 展开 SKU variants，确保每个变体有独立 price、attributes 和 image evidence。
5. 使用 `references/validation-gates.md` 校验。
6. 输出 structured JSON 与 SKU-expanded CSV。
7. 在 Notes 中记录失败 ASIN、缺失字段、不可访问页面和复查建议。

## 强制输出

- Run summary：入口、ASIN 数、SKU 数、失败数。
- Product-level JSON：ASIN 级聚合字段。
- SKU-expanded CSV：每个 SKU variant 独立一行。
- Validation report：字段完整率、SKU count check、image URL check。
- Notes：采集限制、失败原因、未验证项。

## 配套文件

- `references/validation-gates.md`
- `references/output-schema.md`
- `references/duplicate-map.md`
- `examples/sku-expanded-output-example.md`
- `tests/red-cases.md`
