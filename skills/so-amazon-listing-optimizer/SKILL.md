---
name: so-amazon-listing-optimizer
description: |
  Optimize Amazon product listings for maximum conversion and search visibility.
  Use when user mentions "optimize listing", "improve Amazon listing", "listing copy",
  "product title optimization", or requests help with Amazon SEO and conversion optimization.
  中文触发：优化 Amazon/亚马逊 listing、商品标题、五点描述/Bullet Points、A+ 页面、
  listing 转化率、亚马逊 SEO、listing 关键词布局/搜索词优化、卖点文案、
  CTR/CVR 诊断优化、竞品分析后的差异化 listing。新品上架前的 Listing 撰写与现有 Listing 优化改进、
  listing 重写、参考竞品 ASIN 写法、功能卖点突出、防滑/材质等参数卖点。
  不适用：竞品功能/定价/渠道对比矩阵与竞品战略分析（→ mkt-competitor-alternatives /
  pp-competitor-intelligence）；本 skill 只做自家 listing 优化。
  不适用：Momcozy 等品牌私有语境的 listing（→ cbec-amazon-listing-expert）、
  一次性多平台批量生成（→ so-multi-platform-listing-generator）。
version: "1.0.0"
complexity: "standard"
compatibility:
  claude: { status: "native" }
  kimi: { status: "native" }
  cursor: { status: "native" }
  gpt: { status: "bridge", limitations: ["Progressive Disclosure needs simulation"] }
  minimax: { status: "bridge", limitations: ["Chinese optimization needed"] }
input_schema:
  $schema: https://json-schema.org/draft/2020-12/schema
  type: object
  additionalProperties: true
  properties:
    title:
      type: string
      minLength: 1
  required:
  - title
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

# Amazon Listing Optimizer

Optimize Amazon product listings to improve search ranking, click-through rate (CTR), and conversion rate (CVR).

> 使用边界：这是通用、公开、可复用的 Amazon Listing 优化模板，不默认注入品牌私有上下文。
> 如果任务依赖品牌语境、人群切片、品类叙事或私有业务材料，改用 `cbec-amazon-listing-expert`。

## 适用场景

- 新品上架前的Listing撰写
- 现有Listing的优化改进
- CTR低于1%或CVR低于5%时的诊断优化
- 竞品分析后的差异化定位
- 关键词研究与布局

## 使用方法

1. 提供产品基本信息（名称、品类、核心卖点）
2. 提供或进行关键词研究
3. 提供竞品参考（可选）
4. 获取优化后的完整Listing

## 输入

- 产品名称和基本信息
- 目标关键词列表
- 竞品ASIN（可选）
- 现有Listing文案（如为优化场景）
- VOC分析结果（可选，用于痛点挖掘）

## 输出

- 优化后的产品标题（200字符以内，符合Amazon规范）
- 五行卖点（Bullet Points），每点突出一个核心价值
- 产品描述（A+ Content建议）
- 后端搜索词（Backend Keywords）
- 优化建议报告

## 示例

### 输入
```
产品：便携式露营灯
目标市场：美国
核心卖点：超轻量、USB-C快充、IPX7防水、3档亮度调节
目标关键词：camping lantern, portable light, outdoor lamp
```

### 输出
```
标题：Camping Lantern Rechargeable - Ultra-Light Portable LED Light with USB-C Fast Charging, IPX7 Waterproof, 3 Brightness Modes - Perfect for Outdoor Hiking, Emergency, Tent Lighting

卖点：
1. 【超轻便携】仅重180g，单手掌握，挂钩设计方便悬挂
2. 【快速充电】USB-C接口2小时充满，续航长达12小时
3. 【全防水】IPX7级防水，雨天露营无忧
4. 【多档调节】3档亮度+SOS闪烁模式，适应各种场景
5. 【耐用可靠】航空铝合金外壳，抗摔耐用
```

## 注意事项

- 遵守Amazon标题规范（首字母大写，禁用促销词汇）
- 移动端显示优化（前80字符最关键）
- A9算法友好的关键词布局
- 避免关键词堆砌，保持可读性

## 相关Skills

- [da-voc-sentiment-analyzer](./da-voc-sentiment-analyzer) - 获取买家痛点用于卖点提炼
- [pp-competitor-intelligence](./pp-competitor-intelligence) - 竞品Listing分析
- [so-amazon-ppc-analyzer](./so-amazon-ppc-analyzer) - 广告表现反馈优化

## When Not to Use

- 非Amazon平台的Listing（使用multi-platform-listing-generator）
-  purely design/visual optimization needs
-  Pricing strategy decisions
