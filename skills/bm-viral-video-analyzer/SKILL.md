---
name: bm-viral-video-analyzer
description: |
  Analyze and optimize video content for viral potential and engagement.
  Use when user mentions "video optimization", "viral content", "video script",
  "TikTok strategy", "video engagement", or requests help with creating high-performing video content.
  中文触发：视频传播潜力分析、爆款视频拆解、播放量诊断、前3秒钩子分析、
  分镜节奏优化、短视频复盘、带货视频效果分析、平台算法适配建议、
  病毒传播分析、视频 engagement 优化。不适用：社媒日常内容/脚本批量创作
  （→ mkt-social-content）、广告素材制作（→ mkt-ad-creative）。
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

# Viral Video Analyzer

Analyze video content patterns and optimize scripts/structure for maximum viral potential and engagement.

## 适用场景

- 短视频脚本创作
- 视频内容优化
- 病毒传播分析
- 平台算法适配
- 带货视频制作

## 使用方法

1. 提供视频脚本或主题
2. 指定目标平台
3. 获取优化建议

## 输入

- 视频脚本/主题
- 目标平台（TikTok/YouTube/Instagram等）
- 参考视频链接（可选）
- 目标受众

## 输出

- 脚本优化建议
- 结构优化（黄金3秒/高潮/CTA）
- 标题/封面建议
- 音乐/节奏建议
- 发布策略

## 示例

### 输入
```
主题: 便携式蓝牙音箱开箱
平台: TikTok
时长: 30秒
```

### 输出
```
## 视频优化建议

### 结构优化
- 0-3秒: 悬念开场 ("这音质绝了!")
- 4-15秒: 快速展示核心卖点
- 16-25秒: 场景演示 (户外使用)
- 26-30秒: CTA (链接在主页)

### 标题建议
- "露营必备!12小时续航的小钢炮"
- "户外人狂喜!这音箱防水还耐摔"

### 标签建议
#蓝牙音箱 #户外装备 #露营好物
```

## 注意事项

- 不同平台算法偏好不同
- 关注完播率和互动率
- 测试不同版本

## 相关Skills

- [bm-marketing-content-suite](./bm-marketing-content-suite) - 全渠道内容
- [seo-geo-optimizer](./seo-geo-optimizer) - 视频SEO

## When Not to Use

- 长视频深度内容（需单独策略）
- 纯直播内容
