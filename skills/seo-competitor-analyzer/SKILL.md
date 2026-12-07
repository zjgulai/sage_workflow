---
name: seo-competitor-analyzer
description: |
  竞品SEO分析工具。提供竞品页面抓取、SEO策略对比、关键词差距分析、反向链接洞察等竞争情报。
  使用当用户需要分析竞品SEO策略、发现关键词机会、制定超越策略时。
  触发关键词：竞品SEO分析、关键词差距、反向链接分析、竞品监控、SEO竞争情报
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
  - seo-content-optimizer
  - seo-technical-audit
source:
  github: "https://github.com/AgriciDaniel/claude-seo"
  author: "AgriciDaniel"
ecommerce_domain:
  - 销售运营
  - 品牌营销
business_scenarios:
  - 竞品SEO策略分析
  - 关键词机会发现
  - 内容差距分析
  - 外链建设策略
input_requirements:
  - 目标网站URL
  - 竞品网站URL列表
  - 目标关键词列表
  - 分析维度要求
output_deliverables:
  - 竞品对比报告
  - 关键词差距分析
  - 内容策略建议
  - 外链机会清单
input_schema:
  $schema: https://json-schema.org/draft/2020-12/schema
  type: object
  additionalProperties: true
  properties:
    competitor_backlinks:
      type: array
      items:
        type: object
  required:
  - competitor_backlinks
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

### 竞品页面分析
- 页面结构与布局对比
- 内容深度与质量对比
- 关键词使用策略分析
- 用户体验要素对比
- 转化元素分析

### 关键词差距分析
- 竞品排名关键词发现
- 关键词重叠度分析
- 关键词难度评估
- 长尾关键词机会
- 关键词优先级排序

### 反向链接洞察
- 竞品外链来源分析
- 外链质量评估
- 可复制的链接机会
- 品牌提及监控
- 外链建设策略

### 内容策略分析
- 竞品内容类型分布
- 发布频率分析
- 内容表现评估
- 内容空白识别
- 内容超越策略

## 使用方法

```
# 单竞品深度分析
提供目标URL + 竞品URL → 输出详细对比报告

# 多竞品概览
提供目标URL + 竞品列表 → 输出竞争格局分析

# 关键词差距分析
提供关键词列表 + 竞品 → 输出机会关键词

# 外链机会挖掘
提供竞品域名 → 输出外链建设清单
```

## 输出示例

**竞品SEO分析报告**:
```
🔍 竞品SEO分析报告
━━━━━━━━━━━━━━━━━━━━━━━━━━━

【分析对象】
目标网站: https://yourbrand.com
主要竞品: https://competitor-a.com（行业领导者）
         https://competitor-b.com（新兴品牌）
分析日期: 2026-04-08

【关键词份额】
┌──────────────────┬──────────┬──────────┬──────────┬──────────┐
│ 关键词           │ YourRank │ Comp-A   │ Comp-B   │ 机会     │
├──────────────────┼──────────┼──────────┼──────────┼──────────┤
│ wireless earbuds │ #12      │ #2       │ #5       │ 🟡 中高  │
│ bluetooth        │          │          │          │          │
│ headphones       │          │          │          │          │
│ noise cancelling │ #8       │ #3       │ #9       │ 🟢 高    │
│ headphones       │          │          │          │          │
│ sport earbuds    │ #5       │ #4       │ #15      │ 🟢 高    │
│ wireless         │ #20      │ #1       │ #8       │ 🟡 中    │
│ headphones 2026  │          │          │          │          │
│ earbuds for      │ -        │ #6       │ -        │ 🟢 极高  │
│ running          │          │          │          │          │
└──────────────────┴──────────┴──────────┴──────────┴──────────┘

【关键词差距总结】
🔴 落后关键词: 12个（Comp-A排名更高）
🟡 持平关键词: 8个（排名相近，可超越）
🟢 领先关键词: 5个（已超越竞品）
⭐ 机会关键词: 6个（竞品排名但自身未覆盖）

【机会关键词推荐】
1. "earbuds for running" - 搜索量12K/月，难度42
   Comp-A排名#6，Comp-B无排名
   建议: 创建跑步场景专题页面

2. "best workout headphones" - 搜索量8.5K/月，难度38
   Comp-A排名#4，Comp-B排名#11
   建议: 发布对比评测文章

3. "headphones with mic" - 搜索量15K/月，难度45
   Comp-A排名#3，Comp-B排名#7
   建议: 优化现有产品页麦克风卖点

【页面级对比】
对比页面: /products/wireless-earbuds-pro

┌──────────────┬──────────┬──────────┬──────────┐
│ 维度         │ You      │ Comp-A   │ Comp-B   │
├──────────────┼──────────┼──────────┼──────────┤
│ 页面字数     │ 450      │ 1,200    │ 680      │
│ 图片数量     │ 5        │ 12       │ 8        │
│ 视频         │ ❌       │ ✅       │ ✅       │
│ 用户评价     │ 24       │ 156      │ 45       │
│ FAQ          │ ❌       │ ✅(8个)  │ ✅(5个)  │
│ 技术规格表   │ 🟡 简略  │ ✅ 详细  │ 🟡 简略  │
│ 对比图表     │ ❌       │ ✅       │ ❌       │
│ 内链数量     │ 3        │ 8        │ 5        │
└──────────────┴──────────┴──────────┴──────────┘

差距分析:
- 内容深度: 仅为Comp-A的37%，需大幅扩充
- 社交证明: 评价数量严重不足，需加强评论获取
- 多媒体: 缺少产品视频，影响用户体验
- 信息架构: FAQ和对比信息缺失

【反向链接分析】
Comp-A外链概况:
- 总外链数: 2,450
- 高质量外链(DA>50): 156
- 主要来源:
  - 科技媒体: 45%（TechCrunch, The Verge等）
  - 行业博客: 30%
  - 论坛社区: 15%
  - 资源页面: 10%

可复制的链接机会:
1. "Best Wireless Headphones 2026" - TechRadar榜单
   难度: 高 | 预计流量: 500+/月
   策略: 产品送测 + PR outreach

2. "Headphone Buying Guide" - CNET资源页
   难度: 中 | 预计流量: 200+/月
   策略: 提供专家内容合作

3. "Reddit r/headphones Wiki" 
   难度: 低 | 预计流量: 100+/月
   策略: 社区参与，自然推荐

【内容策略建议】
基于竞品分析，建议内容规划:

Q2优先级:
1. 购买指南类（Comp-A流量占比35%）
   - "How to Choose Wireless Headphones"
   - "Noise Cancelling vs Regular: Which to Buy"

2. 对比评测类（高转化内容）
   - "YourBrand vs Comp-A: Side by Side"
   - "Top 10 Wireless Earbuds Under $100"

3. 场景内容（Comp-B弱点）
   - "Best Headphones for Running"
   - "Workout Earbuds: Sweatproof Guide"

【行动建议】
立即执行（本月）:
1. 扩充产品页内容至1,000+词
2. 添加产品视频
3. 创建FAQ Schema
4. 启动评论获取计划

短期（3个月内）:
5. 创建3篇购买指南
6. 联系TechRadar送测
7. 优化6个机会关键词页面

长期（6个月内）:
8. 建立行业博客内容矩阵
9. 达成50+高质量外链
10. 超越Comp-B成为行业#2
```

## 注意事项

1. **合规抓取**: 遵守robots.txt，避免过度抓取被封禁
2. **数据时效**: 竞品数据可能存在滞后，建议交叉验证
3. **动态策略**: 竞品也在优化，需定期更新分析
4. **差异化**: 不要盲目复制，找到自身差异化优势
5. **隐私尊重**: 仅分析公开数据，不涉及商业机密
