---
name: seo-content-optimizer
description: |
  页面内容SEO优化工具。提供关键词密度分析、内容质量评估、Title/Meta优化、内部链接策略等页面级优化建议。
  使用当用户需要优化商品页/文章页SEO、提升关键词排名、改善页面内容质量时。
  触发关键词：内容SEO优化、关键词密度分析、Title优化、Meta描述、内部链接、内容质量评估、
  关键词布局、Title标签、Meta描述优化、页面关键词、on-page SEO、产品页/文章页SEO
version: "1.0.0"
complexity: "standard"
compatibility:
  claude: { status: "native" }
  kimi: { status: "native" }
  cursor: { status: "native" }
  gpt: { status: "bridge" }
  minimax: { status: "bridge" }
parent_skill: seo-main-hub
related_skills:
  - seo-technical-audit
  - seo-competitor-analyzer
source:
  github: "https://github.com/AgriciDaniel/claude-seo"
  author: "AgriciDaniel"
ecommerce_domain:
  - 销售运营
  - 品牌营销
business_scenarios:
  - Listing页面优化
  - 博客文章SEO
  - 产品描述优化
  - 分类页面优化
input_requirements:
  - 目标页面URL或内容
  - 目标关键词列表
  - 竞品参考页面（可选）
output_deliverables:
  - 页面优化建议
  - Title/Meta方案
  - 关键词布局建议
  - 内容优化清单
input_schema:
  $schema: https://json-schema.org/draft/2020-12/schema
  type: object
  additionalProperties: true
  properties:
    content:
      type: string
      minLength: 1
  required:
  - content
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

## 核心功能

### 关键词分析
- 关键词密度计算
- 关键词分布评估（标题/H1/正文/ALT）
- TF-IDF语义分析
- 长尾关键词建议
- 搜索意图匹配

### 页面元素优化
- Title标签优化（长度/关键词/吸引力）
- Meta描述优化（CTR优化）
- H标签层级结构
- 图片ALT标签
- URL可读性

### 内容质量评估
- 内容完整性与深度
- 可读性评分（Flesch指数）
- 原创性检测
- 内容新鲜度
- E-E-A-T评分

### 内部链接策略
- 内部链接机会识别
- 锚文本优化
- 链接深度分析
- 孤岛页面发现
- 权重流动优化

## 使用方法

```
# 单页面优化
提供页面URL + 目标关键词 → 输出页面优化报告

# 批量优化
提供页面列表 + 关键词映射 → 输出批量优化建议

# 竞品对比优化
提供页面URL + 竞品URL + 关键词 → 输出超越策略
```

## 输出示例

**页面内容优化报告**:
```
✍️ 页面SEO优化报告
━━━━━━━━━━━━━━━━━━━━━━━━━━━

【页面信息】
URL: https://example.com/products/wireless-headphones
目标关键词: "wireless headphones", "bluetooth headphones"
分析日期: 2026-04-08

【Title优化】⚠️ 需改进
当前: "Wireless Headphones | Buy Now | Free Shipping"
问题:
- 长度61字符（建议50-60）
- 关键词前置不足
- 缺乏差异化卖点

建议方案:
✅ "Wireless Headphones - Noise Cancelling Bluetooth | Brand Name"
- 长度: 58字符
- 核心词前置
- 增加卖点（降噪）

【Meta描述】❌ 缺失
当前: （未设置，搜索引擎自动抓取）
建议:
✅ "Shop premium wireless headphones with active noise cancelling. 
   30-hour battery, crystal clear sound. Free shipping & 30-day returns."
- 长度: 148字符
- 包含主要关键词
- CTA行动召唤
- 独特卖点（30小时续航）

【H标签结构】⚠️ 需调整
当前:
H1: "Wireless Headphones" ✅
H2: "Product Details" 
H2: "Customer Reviews"

问题:
- 缺少"Features" H2
- H3使用不足（特性详情）

建议结构:
H1: [主关键词]
  H2: Key Features
    H3: Active Noise Cancelling
    H3: 30-Hour Battery Life
  H2: Technical Specifications
  H2: Customer Reviews

【关键词密度】
┌──────────────────┬────────┬────────┬────────┐
│ 关键词           │ 当前   │ 建议   │ 状态   │
├──────────────────┼────────┼────────┼────────┤
│ wireless headphones│ 1.2%  │ 1.5-2% │ 🟡 偏低│
│ bluetooth        │ 0.8%   │ 1-1.5% │ 🟡 偏低│
│ noise cancelling │ 0.3%   │ 0.8-1% │ ❌ 过低│
│ over ear         │ 0.1%   │ 0.5%   │ ❌ 过低│
└──────────────────┴────────┴────────┴────────┘

【内容质量】🟡 中等
字数: 450词（建议800+词用于产品页）
可读性: 65/100（良好）
原创性: 98%（优秀）

建议补充:
- 增加使用场景描述（通勤/运动/办公）
- 添加技术规格对比表
- 补充FAQ部分（3-5个常见问题）

【图片优化】⚠️ 发现问题
图片数量: 8张
ALT标签完整: 3/8 ⚠️
文件大小: 平均850KB（建议<200KB）

待优化图片:
1. hero-image.jpg - 缺ALT，2.1MB ⚠️
2. feature-1.jpg - ALT="image1"（不描述）⚠️
3. feature-2.jpg - 缺ALT ⚠️

【内部链接】✅ 良好
当前内链: 5个
建议增加:
- 链接到"Noise Cancelling Headphones"分类页
- 链接到相关配件"Headphone Cases"
- 添加"How to Choose"指南链接

【优化优先级清单】
P0（立即处理）:
1. 设置优化的Title和Meta描述
2. 补充缺失的ALT标签
3. 压缩图片文件

P1（本周完成）:
4. 增加产品描述字数至800+
5. 优化H标签结构
6. 增加内部链接

P2（持续优化）:
7. 添加FAQ Schema标记
8. 优化关键词密度

【预期效果】
完成P0+P1优化后预计:
- 关键词排名提升 5-15位
- 有机CTR提升 20%
- 页面停留时间增加 30%
```

## 注意事项

1. **关键词堆砌**: 避免过度优化导致关键词堆砌，保持自然阅读
2. **用户体验优先**: SEO优化不能以牺牲用户体验为代价
3. **A/B测试**: 重大Title变更建议先小流量测试
4. **持续更新**: 定期回顾并更新内容保持新鲜度
