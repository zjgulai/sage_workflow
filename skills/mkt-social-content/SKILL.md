---
name: mkt-social-content
description: |
  社交媒体内容批量生成。支持Instagram、Facebook、LinkedIn、Twitter/X、TikTok多平台内容创作。
  Use when user needs social media content creation, content calendars, or short video scripts for organic social.
  Use when user mentions "社媒内容", "Instagram帖子", "TikTok脚本", "内容日历", "社媒运营".
  Do NOT use for paid ad creative (use mkt-ad-creative) or email marketing content.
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
  - mkt-ad-creative
  - mkt-copywriting
  - mkt-launch-strategy
ecommerce_domain:
  - 品牌营销
  - 社媒运营
business_scenarios:
  - 品牌社媒矩阵运营
  - 多平台内容分发
  - 内容日历规划
  - 短视频内容生产
input_requirements:
  - 品牌调性与视觉指南
  - 产品卖点与故事
  - 目标受众画像
  - 平台选择
output_deliverables:
  - 平台适配内容
  - 内容日历模板
  - 短视频脚本
  - Hashtag策略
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

### Instagram内容
- 图文帖子文案（Feed Post）
- Stories互动内容
- Reels短视频脚本
- 购物标签优化

### Facebook内容
- 社群运营帖子
- 广告投放素材文案
- 活动推广内容
- 直播预告脚本

### LinkedIn专业内容
- B2B品牌故事
- 行业洞察分享
- 员工宣传内容
-  Thought Leadership文章

### Twitter/X短内容
- 话题推文串（Threads）
- 热点借势内容
- 品牌声音维护
- 客服响应模板

### TikTok脚本
- 15-60秒短视频脚本
- 热门音频适配
- 挑战赛参与方案
- 产品展示创意

## When to Use

- Create organic social media content for Instagram, Facebook, LinkedIn, Twitter/X, TikTok
- Develop content calendars for social media planning
- Write short video scripts for TikTok/Reels
- Generate hashtag strategies for social posts

## When Not to Use

- Do NOT use for paid ad creative (use mkt-ad-creative instead)
- Do NOT use for email marketing content
- Do NOT use for landing page copy (use mkt-copywriting instead)
- Do NOT use for blog or long-form content

## Usage

```
# Batch content generation
Provide product info + platform list + content quantity

# Content calendar
Provide time period + posting frequency + theme direction

# Short video script
Provide product/topic + target duration + style preference
```

## 输出示例

**TikTok脚本示例**:
```
时长: 30秒
场景: 产品开箱
脚本:
0-3s: 钩子 - "花3000买的耳机，开完箱我沉默了..."
3-15s: 展示包装细节、配件
15-25s: 首次试听反应
25-30s: CTA - "想知道值不值？评论区聊"
```

## 注意事项

1. **平台调性**: 各平台用户习惯不同，避免一刀切
2. **发布时机**: 建议结合平台最佳发布时间
3. **互动维护**: 内容发布后需及时回复评论
