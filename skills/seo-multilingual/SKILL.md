---
name: seo-multilingual
description: |
  多语言SEO优化工具。提供hreflang标签配置、多语言站点架构、地域定向优化、跨境SEO策略等国际化优化方案。
  使用当用户需要搭建多语言网站、优化跨境电商SEO、解决地域排名问题时。
  触发关键词：多语言SEO、hreflang配置、国际化SEO、跨境SEO、地域定向、多语言站点
version: "1.0.0"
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
  - 多语言站点搭建
  - 跨境电商SEO
  - 地域流量优化
  - 语言版本冲突解决
input_requirements:
  - 多语言页面URL列表
  - 目标市场/语言
  - 当前站点架构
output_deliverables:
  - hreflang配置方案
  - 多语言站点架构建议
  - 地域定向策略
  - 实施检查清单
input_schema:
  $schema: https://json-schema.org/draft/2020-12/schema
  type: object
  additionalProperties: true
  properties:
    target_markets:
      type: array
      items:
        type: object
  required:
  - target_markets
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

### hreflang标签配置
- 语言-地域代码生成（en-US, zh-CN, de-DE等）
- hreflang标签格式检查
- x-default设置
- 自引用标签验证
- 错误检测与修复

### 多语言站点架构
- 子目录 vs 子域名 vs ccTLD选择
- URL结构规划（/en/, /zh/等）
- 语言切换器优化
- 避免重复内容问题
- 爬虫引导策略

### 地域定向优化
- 地理定位标签
- 本地内容策略
- 货币与价格显示
- 本地联系方式
- 地图与地址Schema

### 跨境SEO策略
- 各国搜索引擎优化（Google/Baidu/Yandex等）
- 本地化关键词研究
- 文化适配建议
- 合规要求检查

## 使用方法

```
# hreflang配置生成
提供多语言页面列表 → 输出完整hreflang代码

# 站点架构规划
提供目标市场 + 当前架构 → 输出架构建议

# 地域定向优化
提供URL + 目标国家 → 输出地域优化方案

# 多语言SEO审计
提供多语言站点 → 输出审计报告
```

## 输出示例

**多语言SEO配置方案**:
```
🌍 多语言SEO配置方案
━━━━━━━━━━━━━━━━━━━━━━━━━━━

【项目信息】
站点: https://example.com
目标市场: 美国、中国、德国、日本
语言版本: 英语(en)、中文(zh)、德语(de)、日语(ja)
分析日期: 2026-04-08

【当前架构评估】
当前结构: 子目录模式 (/en/, /zh/)
评估: ✅ 推荐，利于SEO权重集中

问题发现:
⚠️ hreflang标签缺失（全站）
⚠️ 语言切换器使用JS跳转（不利于爬虫）
⚠️ 缺少x-default设置
⚠️ 德语和日语页面未提交Sitemap

【hreflang配置方案】

页面: https://example.com/products/headphones

HTML head标签添加:
```html
<link rel="alternate" hreflang="en-us" 
      href="https://example.com/en-us/products/headphones" />
<link rel="alternate" hreflang="zh-cn" 
      href="https://example.com/zh-cn/products/headphones" />
<link rel="alternate" hreflang="de-de" 
      href="https://example.com/de-de/produkte/kopfhorer" />
<link rel="alternate" hreflang="ja-jp" 
      href="https://example.com/ja-jp/products/headphones" />
<link rel="alternate" hreflang="x-default" 
      href="https://example.com/en-us/products/headphones" />
```

HTTP Header方式（可选）:
```
Link: <https://example.com/en-us/products/headphones>; 
      rel="alternate"; hreflang="en-us",
      <https://example.com/zh-cn/products/headphones>; 
      rel="alternate"; hreflang="zh-cn",
      ...
```

Sitemap方式（推荐用于大型站点）:
```xml
<url>
  <loc>https://example.com/en-us/products/headphones</loc>
  <xhtml:link rel="alternate" hreflang="en-us" 
              href="https://example.com/en-us/products/headphones"/>
  <xhtml:link rel="alternate" hreflang="zh-cn" 
              href="https://example.com/zh-cn/products/headphones"/>
  <xhtml:link rel="alternate" hreflang="de-de" 
              href="https://example.com/de-de/produkte/kopfhorer"/>
  <xhtml:link rel="alternate" hreflang="ja-jp" 
              href="https://example.com/ja-jp/products/headphones"/>
  <xhtml:link rel="alternate" hreflang="x-default" 
              href="https://example.com/en-us/products/headphones"/>
</url>
```

【语言-地域代码规范】
✅ 正确格式: language-region
- en-us: 英语-美国
- zh-cn: 中文-中国大陆
- de-de: 德语-德国
- ja-jp: 日语-日本

⚠️ 注意区分:
- zh-cn vs zh-tw vs zh-hk（不同市场）
- en-us vs en-gb vs en-ca（拼写/货币差异）
- es-es vs es-mx（不同市场）

【站点架构建议】

推荐结构（子目录模式）:
```
example.com
├── /en-us/     (美国英语 - 默认)
├── /en-gb/     (英国英语)
├── /zh-cn/     (简体中文)
├── /zh-tw/     (繁体中文)
├── /de-de/     (德语)
├── /ja-jp/     (日语)
└── /fr-fr/     (法语)
```

架构对比:
┌──────────────┬─────────┬─────────┬─────────┐
│ 架构类型     │ SEO权重 │ 维护成本│ 推荐场景│
├──────────────┼─────────┼─────────┼─────────┤
│ 子目录(/en/) │ 集中    │ 低      │ ✅ 推荐 │
│ 子域名(en.)  │ 分散    │ 中      │ 大型站点│
│ ccTLD(.co.uk)│ 独立    │ 高      │ 本土化  │
└──────────────┴─────────┴─────────┴─────────┘

【地域定向优化】

Google Search Console设置:
1. 为每个语言版本添加独立属性
2. 设置地理定位（如适用）
3. 提交对应Sitemap

页面级地域信号:
- 本地货币显示（USD/CNY/EUR/JPY）
- 本地联系方式（电话/地址）
- 本地支付方式
- 配送信息（本地物流）

Schema标记:
```json
{
  "@context": "https://schema.org",
  "@type": "Organization",
  "name": "Example Brand",
  "url": "https://example.com/de-de",
  "address": {
    "@type": "PostalAddress",
    "addressCountry": "DE",
    "addressLocality": "Berlin"
  }
}
```

【各国搜索引擎适配】

🇺🇸 美国 / Google:
- 标准hreflang配置
- 关注Core Web Vitals
- 英语内容质量

🇨🇳 中国 / Baidu:
- ICP备案（必须）
- 简体中文优先
- .cn域名或备案的国际域名
- 注意: Baidu不完全支持hreflang

🇩🇪 德国 / Google.de:
- 德语内容专业度
- GDPR合规提示
- 本地支付方式（SEPA）

🇯🇵 日本 / Google.co.jp + Yahoo:
- 日语本地化程度
- 移动端优先
- 本地支付方式（Konbini等）

【实施检查清单】

Phase 1 - 基础配置:
□ 确定语言-地域代码矩阵
□ 生成全站hreflang标签
□ 添加x-default设置
□ 更新所有页面的head标签

Phase 2 - 技术优化:
□ 创建多语言Sitemap
□ 提交到Search Console
□ 修复重复内容问题
□ 优化语言切换器（HTML链接）

Phase 3 - 内容优化:
□ 本地化关键词研究（每语言）
□ 翻译Meta标签
□ 本地货币/价格显示
□ 本地联系方式

Phase 4 - 监控调整:
□ 监控各语言版本索引状态
□ 跟踪地域排名变化
□ 分析语言切换行为
□ 持续优化本地化内容

【常见问题】
❓ Q: hreflang和Canonical同时使用？
A: 可以，但需指向同一语言版本的规范URL

❓ Q: 部分产品某些语言无对应页面？
A: 使用x-default指向最接近的版本，或暂时不设置hreflang

❓ Q: 机器翻译内容是否可行？
A: 短期可用，但建议逐步人工优化以确保质量

【预期效果】
正确实施后预计:
- 各地区搜索引擎正确识别目标市场
- 重复内容问题减少80%
- 地域相关排名提升20-40%
- 用户跳出率降低（语言匹配度提升）
```

## 注意事项

1. **代码格式**: hreflang必须使用正确的ISO代码格式
2. **双向验证**: 所有语言版本必须互相引用
3. **x-default**: 必须设置，指向最通用的版本
4. **完整映射**: 每个语言版本都需要包含所有hreflang标签
5. **避免混合**: 不要在同一页面混合多种hreflang实现方式
