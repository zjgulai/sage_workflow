---
name: mkt-competitor-alternatives
description: |
  竞品替代方案与差异化定位。提供竞品分析、替代方案矩阵、差异化定位策略、竞争话术。
  Use when user needs competitor analysis, differentiation strategy, or competitive positioning.
  Use when user mentions "竞品分析", "竞品替代", "差异化定位", "竞争对比", "alternative-to".
  Do NOT use for general market research or product strategy without competitive focus.
version: "1.0.0"
complexity: "standard"
compatibility:
  claude: { status: "native" }
  kimi: { status: "native" }
  cursor: { status: "native" }
  gpt: { status: "bridge" }
  minimax: { status: "bridge" }
parent_skill: marketingskills
related_skills:
  - mkt-copywriting
  - mkt-launch-strategy
  - mkt-ad-creative
ecommerce_domain:
  - 品牌营销
  - 产品定位
business_scenarios:
  - 竞品对标分析
  - 差异化定位声明
  - 销售话术准备
  - Alternative-to页面
input_requirements:
  - 主要竞品列表
  - 自身产品特点
  - 目标市场定位
  - 竞品优劣势
output_deliverables:
  - 竞品分析矩阵
  - 差异化定位声明
  - 竞争话术脚本
  - Alternative-to页面文案
input_schema:
  $schema: https://json-schema.org/draft/2020-12/schema
  type: object
  additionalProperties: true
  properties:
    input:
      type: string
      minLength: 1
    output:
      type: string
      minLength: 1
    model:
      type: string
      minLength: 1
    api_key:
      type: string
      minLength: 1
    format:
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
  - llm.openai-compatible
  risk_level: medium
  side_effects:
  - external_provider_request
  - local_file_write
  approval_required: true
  network_access: restricted
---

## 核心功能

### 竞品分析
- 竞品功能对比矩阵
- 定价策略分析
- 市场定位对比
- SWOT分析

### 替代方案矩阵
- "我们 vs 竞品X"对比表
- 适用场景差异
- 用户画像匹配
- 迁移成本分析

### 差异化定位
- 独特价值主张（UVP）
- 定位声明撰写
- 差异化锚点识别
- 品类创新定位

### 竞争话术
- 销售异议处理
- 竞品提及应对
- 正面比较话术
- 迁移说服策略

## When to Use

- Analyze competitors and create comparison matrices
- Develop differentiation positioning strategies
- Create "alternative-to" landing page content
- Prepare competitive sales talking points

## When Not to Use

- Do NOT use for general market research without competitive focus
- Do NOT use for product strategy unrelated to positioning
- Do NOT use for pricing strategy alone (should include competitive context)
- Do NOT use for internal product planning without external positioning needs

## Usage

```
# Competitor analysis
Provide competitor names + analysis dimensions + information sources

# Differentiation positioning
Provide product features + target competitors + target audience

# Alternative-to page
Provide main benchmark competitors + key differentiation advantages
```

## 输出示例

**竞品对比矩阵（简化）**:

| 特性 | 我们 | 竞品A | 竞品B |
|------|------|-------|-------|
| 价格 | $29/月 | $49/月 | $99/月 |
| 核心功能X | ✓ | ✓ | ✗ |
| 核心功能Y | ✓ | ✗ | ✓ |
| 适用场景 | 中小企业 | 大企业 | 个人用户 |

**差异化定位声明**:
"对于[目标用户]来说，[产品名]是[品类]中唯一能[独特价值]的解决方案，不同于[竞品]，我们[关键差异]。"

## 注意事项

1. **客观真实**: 对比需基于事实，避免误导
2. **动态更新**: 竞品情况变化需及时更新分析
3. **聚焦差异**: 强调真正对用户有价值的差异
4. **尊重对手**: 避免恶意贬低，保持专业
