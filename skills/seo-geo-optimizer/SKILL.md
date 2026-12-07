---
name: seo-geo-optimizer
description: |
  GEO/AI搜索优化工具（解耦版）。提供AI搜索结果占位、Product Schema优化、AI Shopping可见性提升、结构化数据生成等AI时代SEO方案。
  支持多平台适配器架构：Google SGE、Bing Copilot，内置结构化数据生成器。
  使用当用户需要优化AI搜索可见性、提升AI推荐位展示、适应LLM驱动的搜索时代时。
  触发关键词：GEO优化、AI搜索优化、Product Schema、AI Shopping、结构化数据、LLM可见性
version: "2.0.0"
complexity: "complex"
compatibility:
  claude: { status: "native" }
  kimi: { status: "native" }
  cursor: { status: "native" }
  gpt: { status: "bridge" }
  minimax: { status: "bridge" }
parent_skill: seo-main-hub
related_skills:
  - seo-technical-audit
  - seo-content-optimizer
source:
  github: "https://github.com/AgriciDaniel/claude-seo"
  author: "AgriciDaniel"
ecommerce_domain:
  - 销售运营
  - 品牌营销
business_scenarios:
  - AI搜索可见性优化
  - AI Shopping占位
  - 生成式引擎优化
  - 语音搜索优化
  - 知识图谱占位
input_requirements:
  - 产品/页面信息
  - 目标AI平台（Google SGE/Bing Copilot等）
  - 当前Schema标记（如有）
output_deliverables:
  - Schema标记方案
  - AI优化建议
  - 结构化数据代码
  - AI可见性提升策略
input_schema:
  $schema: https://json-schema.org/draft/2020-12/schema
  type: object
  additionalProperties: true
  properties:
    params:
      type: object
      additionalProperties: true
  required:
  - params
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

## 平台适配器架构

本 Skill 采用**多平台适配器架构**解耦外部依赖：

```
┌─────────────────────────────────────────────────────────┐
│                    GEOChecker                           │
│  ┌──────────────┐  ┌──────────────┐  ┌──────────────┐  │
│  │ Google SGE   │  │  Bing        │  │   Perplexity │  │
│  │   Adapter    │  │  Copilot     │  │   Adapter    │  │
│  └──────┬───────┘  └──────┬───────┘  └──────┬───────┘  │
│         └──────────────────┴──────────────────┘         │
│                      统一接口层                          │
└─────────────────────────────────────────────────────────┘
```

**支持的平台适配器**:
| 适配器 | 类型 | 配置要求 | 说明 |
|--------|------|---------|------|
| `google_sge` | API | GOOGLE_SEARCH_CONSOLE_API_KEY | Search Console 数据推断 |
| `bing_copilot` | API | BING_SEARCH_API_KEY | Bing Search API 推断 |
| `mock_*` | 内置 | 无 | 模拟数据，始终可用 |

### 适配器选择优先级
1. **真实适配器**（首选）：基于真实 API 数据
2. **Mock 适配器**（降级）：模拟数据用于测试和演示

## 结构化数据生成器

内置 Schema.org 结构化数据生成器：

```
┌─────────────────────────────────────────────────────────┐
│                 SchemaGenerator                         │
│  ┌──────────┐ ┌──────────┐ ┌──────────┐ ┌──────────┐   │
│  │ Product  │ │   FAQ    │ │  HowTo   │ │  Local   │   │
│  │  Schema  │ │  Schema  │ │  Schema  │ │ Business │   │
│  └──────────┘ └──────────┘ └──────────┘ └──────────┘   │
└─────────────────────────────────────────────────────────┘
```

**支持的 Schema 类型**:
| Schema | 用途 | 必需字段 |
|--------|------|---------|
| `Product` | 产品页面 | name, offers |
| `FAQPage` | FAQ 内容 | questions |
| `HowTo` | 步骤指南 | name, description, step |
| `Review` | 评价内容 | itemReviewed, reviewRating |
| `LocalBusiness` | 本地商家 | name, address |

## 快速开始

### 使用 Mock 适配器（无需配置）

```python
from platforms import create_geo_checker

# Mock 适配器始终可用
checker = create_geo_checker(use_mock=True)
results = checker.check_all('https://example.com', 'best wireless earbuds')

for platform, report in results.items():
    if report and report.is_visible:
        print(f"{platform}: 可见于位置 {report.position}")
```

### 使用真实 API（推荐）

```bash
# 设置 Google Search Console API
export GOOGLE_SEARCH_CONSOLE_API_KEY="your_api_key"
export GOOGLE_SERVICE_ACCOUNT_JSON="path/to/service_account.json"

# 设置 Bing Search API
export BING_SEARCH_API_KEY="your_api_key"
```

```python
from platforms import create_geo_checker

# 自动检测可用适配器，优先使用真实 API
checker = create_geo_checker()
results = checker.check_all('https://example.com', 'query')

# 查看适配器状态
print(checker.get_status())
```

### 生成结构化数据

```python
from schema_generator import ProductSchema, FAQSchema

# 生成 Product Schema
product = ProductSchema({
    'name': 'YourBrand Pro Wireless Earbuds',
    'description': '40-hour battery life wireless earbuds',
    'sku': 'YB-PRO-001',
    'brand': 'YourBrand',
    'image': ['https://example.com/product.jpg'],
    'offers': {
        'price': '149.00',
        'currency': 'USD',
        'availability': 'https://schema.org/InStock'
    },
    'aggregateRating': {
        'value': '4.8',
        'count': '2400'
    }
})

# 输出 JSON-LD
print(product.to_json_ld())

# 输出 HTML script 标签
print(product.to_html())
```

### 生成 FAQ Schema

```python
from schema_generator import FAQSchema

faq = FAQSchema({
    'questions': [
        {
            'question': 'What is the battery life?',
            'answer': '40 hours of continuous playback.'
        },
        {
            'question': 'Does it support noise cancelling?',
            'answer': 'Yes, ANC Pro technology is included.'
        }
    ]
})

# 验证数据
if faq.validate():
    print(faq.to_html())
else:
    print(faq.get_errors())
```

## 降级策略

当 API 不可用时，自动降级到 Mock：

```python
from platforms import create_geo_checker

# 自动检测并选择可用适配器
checker = create_geo_checker()

# 降级链: google_sge → mock_google_sge
#          bing_copilot → mock_bing_copilot
```

## 核心功能

### AI搜索优化(GEO)
- AI Overview占位策略
- 生成式搜索优化
- 直接回答优化
- 特征片段(Featured Snippet)优化
- People Also Ask占位

### Product Schema优化
- 产品结构化数据生成
- 价格/库存/评价标记
- 产品变体处理
- 本地商家Schema
- FAQ/HowTo Schema

### AI Shopping可见性
- Google Shopping优化
- 产品 feed 优化
- 视觉搜索优化
- 购买路径简化
- AI推荐位优化

### 多模态搜索
- 图片搜索优化
- 视频内容标记
- 语音搜索适配
- 视觉AI友好格式

## 使用方法

```
# AI搜索可见性检查
提供页面URL + 目标查询 → 输出GEO可见性报告

# Product Schema生成
提供产品信息 → 输出完整Schema代码

# AI Shopping优化
提供产品Feed → 输出Shopping优化方案

# 语音搜索优化
提供内容 → 输出语音友好版本
```

## 输出示例

**GEO/AI搜索可见性报告**:
```
🤖 AI搜索可见性报告
━━━━━━━━━━━━━━━━━━━━━━━━━━━

【项目信息】
目标页面: https://example.com/products/wireless-earbuds-pro
目标查询: best wireless earbuds 2026
分析日期: 2026-04-08

【平台覆盖度】
┌──────────────┬──────────┬──────────┬────────┐
│ 平台          │ 可见性   │ 位置     │ 状态   │
├──────────────┼──────────┼──────────┼────────┤
│ Google SGE   │ ❌ 不可见 │ -        │ 需优化 │
│ Bing Copilot │ ✅ 可见   │ 位置 #2  │ 良好   │
└──────────────┴──────────┴──────────┴────────┘

【Google SGE 分析】
当前状态: 未被AI引用
可能原因:
- 缺少结构化产品对比表
- 没有明确的产品优势总结
- 缺乏权威评测引用

【优化建议】
1. 添加 Product Schema 标记
2. 创建AI友好的产品对比表
3. 优化FAQ Schema
4. 建立品牌权威内容

【Schema 代码】
<script type="application/ld+json">
{
  "@context": "https://schema.org",
  "@type": "Product",
  "name": "YourBrand Pro Wireless Earbuds",
  ...
}
</script>
```

## 架构变更记录

| 版本 | 变更 | 日期 |
|------|------|------|
| v2.0.0 | 解耦外部依赖，引入平台适配器架构 | 2026-04-09 |
| v1.0.0 | 初始版本，纯文档指南 | - |

## 注意事项

1. **API 配置**: Google SGE 和 Bing Copilot 需要 API 密钥，如未配置会自动降级到 Mock
2. **Mock 数据**: 模拟适配器用于测试和演示，不反映真实可见性
3. **Schema 验证**: 生成的结构化数据建议用 Google Rich Results Test 验证
4. **多平台**: 不只关注Google，Bing Copilot 也在增长
5. **持续监控**: GEO优化需定期复查，建议每月检查一次可见性
