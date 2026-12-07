---
name: bm-brand-voice-extractor
description: |
  Extract and define brand voice guidelines from existing content and brand materials.
  Use when user mentions "brand voice", "tone of voice", "brand guidelines",
  "brand personality", or requests help with defining consistent brand communication style.
  中文触发：品牌语调、品牌声音、tone of voice、语气规范、品牌人格、用词习惯、
  禁忌表达、全渠道表达一致、品牌语调定义、内容风格指南、品牌一致性维护、
  多语言品牌适配。从客服记录、官网文案、社媒帖子等现有内容提炼品牌语气。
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

# Brand Voice Extractor

Analyze existing brand content to extract and formalize brand voice guidelines for consistent communication.

## 适用场景

- 品牌语调定义
- 内容风格指南制定
- 品牌一致性维护
- 多语言品牌适配
- 新员工品牌培训

## 使用方法

1. 提供品牌现有内容样本
2. 指定品牌定位
3. 获取品牌语音指南

## 输入

- 品牌内容样本（网站/社媒/广告）
- 品牌定位描述
- 目标受众
- 竞品参考（可选）

## 输出

- 品牌人格画像
- 语调特征（4维度）
- 用词规范
- 句式偏好
- 禁忌清单
- 应用示例

## 示例

### 输入
```
品牌: XYZ Audio
样本: [网站文案/社媒内容/广告]
定位: 年轻活力的户外音频品牌
```

### 输出
```
## 品牌语音指南

### 品牌人格
- 年龄: 28岁
- 性格: 活力、专业、亲和
- 角色: 户外爱好者的伙伴

### 语调维度
- 正式 ↔ 随意: 7/10 (偏随意)
- 严肃 ↔ 幽默: 6/10 (适度幽默)
- 尊重 ↔ 挑战: 5/10 (平衡)
- 理性 ↔ 感性: 6/10 (偏感性)

### 用词规范
✅ 使用: 炫酷、震撼、陪伴、探索
❌ 避免: 专业术语堆砌、过度承诺

### 示例
- 网站标题: "让好音乐陪你走得更远"
- 社媒文案: "周末露营，带上XYZ就对了"
```

## 注意事项

- 基于真实内容提取
- 定期更新以适应品牌演变
- 全渠道一致性

## 相关Skills

- [bm-marketing-content-suite](./bm-marketing-content-suite) - 内容生成
- [gtm-icp-profiler](./gtm-icp-profiler) - 受众画像

## When Not to Use

- 品牌重塑（需从策略层面重新定义）
- 无现有内容的新品牌
