---
name: cbec-etsy-seo-optimizer
description: |
  优化 Etsy Listing，将 Etsy 作为 Momcozy 品牌入口、定制化试验场和 Pinterest 协同流量通道。当用户提及"Etsy SEO"、"Etsy关键词"、"Etsy优化"、"Etsy标签"、"eRank"、"Etsy Listing"或需要在 Etsy 平台开展品牌业务时使用。
  触发词：Etsy SEO、Etsy关键词、Etsy优化、Etsy标签、eRank、Etsy Listing。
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

# Etsy Listing 优化

本 Skill 的唯一职责：让 Etsy 不只是一个“小平台 SEO 位”，而是 **Momcozy 品牌体验的低门槛入口**。

所以它不只做关键词和标签，还要判断：

**这个 Etsy Listing 如何同时承担搜索入口、品牌占位和流量外溢。**

---

## 重新定位 Etsy：不是主战场，而是入口位

对于 Momcozy 这类品牌，Etsy 更适合承接：

- 定制化
- 送礼需求
- 个性化纪念场景
- Pinterest 可传播内容

因此优化目标不应只有“排名更高”，还应包括：

- 能否扩大品牌关键词存在感
- 能否让用户第一次接触 Momcozy
- 能否把 Etsy 流量变成更深层品牌关系

---

## 标准工作流

### 第一步：先明确 Etsy 在这条产品线里的角色

每个 Listing 先判断它属于哪种角色：

| 角色 | 含义 |
|------|------|
| 搜索入口型 | 主要吃 Etsy 站内自然搜索 |
| 品牌触点型 | 让用户第一次认识 Momcozy |
| 定制实验型 | 测试个性化需求与新场景 |
| Pinterest 承接型 | 为外部内容流量提供落点 |

角色不同，SEO 策略也不同。

---

### 第二步：做关键词，但别只做类目词

关键词至少分 3 类：

- 类目词
- 送礼/场景词
- 品牌占位词

例如不只优化：

- personalized baby blanket

还要考虑：

- new mom gift
- nursery keepsake
- Momcozy baby gift

因为 Etsy 不只是交易搜索，也有很强的“礼物灵感”和“场景灵感”属性。

---

### 第三步：把标题和标签当作“入口矩阵”

前段负责锁定主意图，后段负责覆盖场景和礼物语境。

### 优先级建议

| 区块 | 任务 |
|------|------|
| 标题前段 | 类目主词 + 高意图变体 |
| 标题后段 | 场景词、礼物词、定制词 |
| 标签前半 | 重复核心主意图 |
| 标签后半 | 拓展到 Pinterest 语境和送礼语境 |

---

### 第四步：加入 Pinterest 协同思维

Etsy 很多流量并不只来自站内。

如果某个产品天生适合：

- 收藏图传播
- 视觉灵感图
- 礼物清单图

那标题、主图、描述里的表达就要和 Pinterest 搜索语境兼容。

所以优化时要额外判断：

- 这个 Listing 有没有天然可被保存/转发的视觉主题
- 描述和标题是否足够“灵感化”，而不只是“商品参数化”

---

### 第五步：输出“入口策略”

最终不要只交付关键词表，而要交付：

```text
这个 Listing 在 Etsy 的角色：
主打搜索入口：
主打送礼/场景入口：
是否适合承接 Pinterest：
是否值得做品牌关键词占位：
```

---

## 输出格式

### 1. Listing 角色

```text
产品：
Etsy 角色：
主要目标：
```

### 2. 关键词结构

```text
类目词：
场景词：
礼物词：
品牌占位词：
```

### 3. 标题与标签策略

```text
标题方向：
13 标签分工：
前半钉住什么：
后半扩什么：
```

### 4. 流量协同判断

```text
是否适合 Pinterest：
为什么：
是否适合引入品牌私域：
怎么引导：
```

---

## 常见错误

| 错误 | 为什么错 |
|------|------|
| 把 Etsy 当成缩小版 Amazon | 会忽略礼物、定制和灵感发现的流量属性 |
| 只做类目词，不做场景词 | 会错失更高意图的入口 |
| 完全不考虑品牌占位 | Etsy 入口价值被浪费 |
| 不看 Pinterest 协同 | 会低估外部传播价值 |

---

## 速查手册

**Etsy 不只是 SEO 位，也是品牌触点。**

**关键词不只要覆盖“买什么”，还要覆盖“为什么买、送给谁、在什么场景下买”。**
