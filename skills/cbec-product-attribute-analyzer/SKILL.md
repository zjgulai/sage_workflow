---
name: cbec-product-attribute-analyzer
description: |
  分析品类中哪些属性组合真正贡献销量，判断空白组合是伪机会还是真需求机会。当用户提及"属性分析"、"品类画像"、"属性组合"、"销量加权"、"市场结构"或需要产品结构机会分析时使用。
  触发词：属性分析、品类画像、属性组合、销量加权、市场结构。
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
    products:
      type: array
      items:
        type: object
    config:
      type: object
      additionalProperties: true
  required:
  - products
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

# 产品属性分析器

本 Skill 的唯一职责：找出 **哪些属性组合正在赢，哪些看似空白但未必值得做，哪些才是 Momcozy 应该认真验证的结构机会**。

它不是简单做三维标签统计，而是要完成：

**供给结构分析 + 需求交叉验证。**

**默认业务语境**

- 品牌：Momcozy
- 品类：母婴硬件、纺织、硅胶与喂养相关周边
- 主渠道：Amazon US / EU
- 典型用途：形态空白识别、属性组合机会验证、价位带属性价值判断

> 使用边界：它负责结构机会验证，不负责直接决定是否进入市场；进入裁决交给 `cbec-market-viability-auditor`，方向优先级交给 `cbec-market-insight-selector`。

---

## 为什么只做属性份额统计不够

很多分析会告诉你：

- 哪种形态占比高
- 哪种材质占比高
- 哪种设计元素出现得多

但这还不够，因为"没人做"可能有两种完全不同的原因：

1. 真的没人想到
2. 大家都知道，但根本没需求或做不出来

所以本 Skill 必须在属性空白之后，再补一层判断：

**这是需求空白，还是供给空白，还是伪机会。**

---

## 硬性规则

1. 所有份额默认按销量加权，不用 ASIN 数量冒充市场占比
2. 先出表，再出图
3. 标签先标准化，再打标
4. 属性空白必须做需求验证，不能直接下机会结论

---

## 标准工作流

### 第一步：采样与三维标签

样本建议 50-100 个 ASIN。

每个 ASIN 至少打 3 个维度：

- 结构/形态
- 材质/工艺
- 设计元素/功能特征

如果信息不明确，标注"未明示"，不要猜。

---

### 第二步：销量加权结构分析

输出以下两类表：

1. 每个维度的销量加权份额表
2. 三维组合表

重点不是只有"谁最大"，还要看：

- 是否一超多强
- 是否已经形成默认标准配置
- 哪些组合虽然少，但单个 ASIN 的销量效率高

---

### 第三步：识别空白组合

对低供给或少见组合做初筛，列出：

- 市场几乎没人做
- 只有少量卖家做
- 有卖家做但销量效率异常高

这些都只是"候选空白"，不是最终机会。

---

### 第四步：做需求端交叉验证

这是本 Skill 的关键增强。

每个候选空白组合，都要额外回答：

| 验证问题 | 典型来源 |
|------|------|
| 用户是否真的在搜这种组合？ | 搜索联想、关键词工具 |
| 用户是否明确提过这种愿望？ | 评论、Reddit、TikTok、Q&A |
| 用户是否在自行 hack 或 DIY 这个组合？ | 社媒帖子、教程、视频评论 |
| 没人做是因为没需求，还是因为成本/技术太难？ | 竞品缺位、价格带、结构复杂度 |

### 结论类型

| 类型 | 含义 |
|------|------|
| 伪空白 | 没人做，因为没人要 |
| 困难空白 | 有需求，但被技术/成本挡住 |
| 可进攻空白 | 有需求，供给还弱，Momcozy 有能力切入 |

---

### 第五步：加上属性价值弹性

同一个属性，在不同价格带里价值不同。

例如：

- "静音"在低价带可能只是加分项
- 在高价带却可能成为必须项

所以每个重要属性最好补一层：

| 属性 | 低价带价值 | 中价带价值 | 高价带价值 |
|------|------|------|------|
| 静音 | ... | ... | ... |
| 便携 | ... | ... | ... |
| 可拆洗 | ... | ... | ... |

这能帮助 Momcozy 判断：某个属性究竟该做成"标配"、还是"溢价点"。

---

## 输出格式

### 1. 结构总览

```text
样本量：
站点：
时间：
三维标签定义：
```

### 2. 销量加权结果

- 分维度表
- 三维组合表

### 3. 候选空白组合

```text
组合名称：
当前供给状态：
销量效率：
初步判断：
```

### 4. 需求交叉验证

```text
搜索信号：
VoC 信号：
DIY/hack 信号：
技术/成本障碍：
最终归类：伪空白 / 困难空白 / 可进攻空白
```

### 5. Momcozy 机会判断

```text
哪些组合适合 Momcozy：
理由：
建议进入价位带：
下一步需要哪个 Skill 承接：
```

### 下游路由约定

- 结构机会成立但仍需判断市场方向时，转交 `cbec-market-insight-selector`
- 结构机会成立且需判断是否值得进入时，转交 `cbec-market-viability-auditor`
- 属性机会已经明确且需转成产品概念时，转交 `cbec-ai-product-designer`

---

## 常见错误

| 错误 | 为什么错 |
|------|------|
| 只看到"没人做"就说是机会 | 很多时候只是没需求 |
| 不看价位带 | 同一属性在不同价位里的价值完全不同 |
| 只做供给分析，不做需求验证 | 会把结构空白误当需求空白 |
| 只看总份额，不看单个 ASIN 效率 | 会错过高效小众组合 |

---

## 速查手册

**空白不等于机会。**

**先看供给缺位，再看需求证据。**

**最终要找的是 Momcozy 能做、用户也真想要的属性组合。**
