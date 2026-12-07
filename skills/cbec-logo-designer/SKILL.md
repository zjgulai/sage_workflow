---
name: cbec-logo-designer
description: |
  为 Momcozy 或子品牌设计 Logo，确保在竞品视觉中占据认知空白、提高记忆度和品牌识别。当用户提及"Logo设计"、"品牌标志"、"视觉识别"、"子品牌标志"、"品牌符号"或需要母婴品牌视觉设计时使用。
  触发词：Logo设计、品牌标志、视觉识别、子品牌标志、品牌符号、
  Logo方向稿、吊牌标识、社媒头像标识、字标、图形标识、包装压印标识、
  品牌视觉稿、新品线视觉识别。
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

# 品牌与子品牌 Logo 提案

本 Skill 的唯一职责：设计 **能在竞争环境里被一眼认出并记住的 Logo 方向**。

它不是单纯提供三种审美方案，而是要先回答：

**在 Elvie、Medela、Willow 等品牌已经占据部分视觉认知后，Momcozy 应该占据哪个仍然空着的认知位置。**

**默认业务语境**

- 品牌：Momcozy 或其子品牌 / 新品线
- 品类：孕产、哺乳、喂养、服饰与护理相关
- 主使用场景：包装、电商主图、站点、社媒头像、吊牌与五金压印

> 使用边界：它负责品牌标志方向，不负责完整品牌视觉系统、不负责包装结构设计，也不替代商标检索和法务确权。

---

## 核心方法论：认知空白占位

先做竞品视觉审计，再出 Logo。

### 典型竞品认知示意

| 品牌 | 视觉联想 |
|------|------|
| Elvie | 极简科技、冷静高级 |
| Medela | 医疗信任、专业理性 |
| Willow | 柔和现代、生活方式化 |

在这类环境下，Momcozy 的 Logo 不能只是“也很简洁”，而要明确判断：

**我们要让用户一眼联想到什么，而不是避免联想到什么。**

---

## 标准工作流

### 第一步：竞品视觉审计

至少回答 3 个问题：

1. 竞品主标在符号、字重、曲线、色彩上各自传递什么气质？
2. 这些气质里，哪些已经拥挤？
3. Momcozy 最值得抢占的认知空白是什么？

示例空白方向：

- 温暖但智能
- 柔和但专业
- 母性关怀但不低幼

---

### 第二步：设定认知目标，而不是先定风格

每套方案先写一句：

```text
用户看到这枚 Logo 后，第一反应应该是什么？
```

例如：

- “这是一个真正理解妈妈生活的品牌”
- “这是可信赖但不冰冷的专业品牌”
- “这是现代、温暖、好记的品牌”

---

### 第三步：评估记忆度

每个方案都要回答：

| 问题 | 说明 |
|------|------|
| 是否有一个可独立识别的符号？ | 不依赖整串字母也能记住 |
| 缩小后是否还能认出？ | 适配头像、包装角标、五金压印 |
| 是否太像行业默认极简标？ | 防止“好看但没记忆点” |
| 是否适合后续子品牌延展？ | 有无系统性 |

Logo 不是海报。越小越能记住，越说明它有效。

---

### 第四步：输出 3 套方向，但必须是 3 种认知策略

不能只是：

- 一套金色
- 一套粉色
- 一套扁平

而应该是：

- 一套偏“温暖智能”
- 一套偏“柔和专业”
- 一套偏“女性自我掌控感”

每套都要说明：

- 认知目标
- 图形逻辑
- 字标关系
- 为什么对 Momcozy 有意义

---

## 输出格式

```text
## 竞品视觉审计
...

## 方案 1
认知目标：
图形逻辑：
字标关系：
记忆度判断：
为什么适合 Momcozy：

## 方案 2
...

## 方案 3
...
```

---

## 常见错误

| 错误 | 为什么错 |
|------|------|
| 先选风格，再想品牌定位 | Logo 会变成审美练习 |
| 跟竞品一样极简 | 最后只有“看起来也不错”，没有识别度 |
| 图形太装饰化 | 难以形成长期记忆 |
| 只讲美感，不讲认知 | 无法支撑品牌策略 |

---

## 速查手册

**先找认知空白，再做图形。**

**先做记忆点，再做风格。**

**真正好的 Logo 不是“好看”，而是“被看见后记得住”。**
