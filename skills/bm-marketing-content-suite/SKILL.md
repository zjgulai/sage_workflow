---
name: bm-marketing-content-suite
description: |
  Generate comprehensive marketing content across multiple channels and formats.
  Use when user mentions "marketing content", "copywriting", "ad creative",
  "content calendar", or requests help with creating marketing materials for campaigns.
  中文触发：营销物料、多渠道内容套件、广告+社媒+邮件+落地页统一产出、
  campaign 内容、newsletter、内容日历、大促推广物料、社媒内容批量生成、
  邮件营销序列、新品上市营销内容、营销活动素材、全渠道内容包、
  官网活动页、行业干货内容、品牌 newsletter。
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

# Marketing Content Suite

Generate marketing content for multiple channels including ads, emails, social media, and landing pages.

## 适用场景

- 新品上市营销内容
- 多渠道内容统一产出
- 营销活动素材准备
- 社媒内容批量生成
- 邮件营销序列

## 使用方法

1. 定义产品/品牌信息
2. 选择目标渠道
3. 指定内容调性
4. 获取全套营销内容

## 输入

- 产品/品牌信息
- 目标受众画像
- 渠道列表
- 内容调性要求
- 竞品参考（可选）

## 输出

- 广告文案（多版本A/B测试）
- 社媒帖子（各平台适配）
- 邮件序列
- 落地页文案
- 视频脚本

## 示例

### 输入
```
产品: 便携式蓝牙音箱
受众: 25-40岁户外爱好者
渠道: Facebook, Instagram, Email
调性: 活力、年轻、专业
```

### 输出
```
## 营销内容包

### Facebook广告
[标题] 12小时续航，让音乐陪伴每一程
[正文] 户外探险不孤单...
[CTA] 立即购买

### Instagram帖子
[视觉描述] 山顶日落场景，产品特写
[文案] 登顶时刻，值得配好音乐...
[Hashtags] #OutdoorLife #MusicOnTheGo

### 邮件序列
- 欢迎邮件
- 产品故事
- 限时优惠
- 用户证言
```

## 注意事项

- 各平台内容需差异化
- 保持品牌调性一致
- 注意合规要求

## 相关Skills

- [bm-brand-voice-extractor](./bm-brand-voice-extractor) - 品牌语调定义
- [bm-viral-video-analyzer](./bm-viral-video-analyzer) - 视频内容优化
- [seo-geo-optimizer](./seo-geo-optimizer) - 搜索优化

## When Not to Use

- 纯产品Listing内容（使用amazon-listing-optimizer）
- 单渠道深度内容（使用专用Skill）
