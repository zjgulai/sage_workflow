---
name: cbec-customer-voice-analyzer
description: |
  整合多平台用户反馈（Amazon评论、Reddit、TikTok、YouTube、Facebook等），生成可执行的改品、文案和竞品策略洞察。当用户提及"VoC"、"客户之声"、"评论分析"、"用户痛点"、"竞品反馈"、"改品方向"或需要跨平台用户声音分析时使用。
  触发词：VoC、客户之声、评论分析、用户痛点、竞品反馈、改品方向、
  用户声音、跨品牌/跨平台对比、共同抱怨、谁在解决什么问题。
version: "1.0.2"
complexity: "complex"
compatibility:
  claude: { status: "native" }
  kimi: { status: "native" }
  cursor: { status: "native" }
  gpt: { status: "bridge" }
  minimax: { status: "bridge" }
triggers:
  keywords:
    - "跨平台 VOC"
    - "跨平台用户反馈"
    - "客户之声"
    - "竞品反馈"
    - "犹豫和迁移"
  phrases:
    - "重建用户为什么"
    - "跨平台评论分析"
    - "购买决策旅程"
  contexts:
    - "整合 Amazon、Reddit、TikTok、YouTube 等多平台反馈"
    - "竞品 VoC 矩阵与购买决策旅程"
when_not_to_use:
  - "单帖及评论串"
  - "Reddit 对比帖"
  - "单页分析"
  - "单平台批量评论情感统计"
  - "长期社媒舆情监控"
input_schema:
  $schema: "https://json-schema.org/draft/2020-12/schema"
  type: object
  additionalProperties: false
  required: [feedback]
  properties:
    feedback:
      description: 扁平反馈列表，或按平台名分组的反馈列表映射。
      oneOf:
        - type: array
          items:
            $ref: "#/$defs/feedback_record"
        - type: object
          additionalProperties:
            type: array
            items:
              $ref: "#/$defs/feedback_record"
    config:
      type: object
      additionalProperties: false
      properties:
        brands:
          type: array
          minItems: 1
          items: { type: string, minLength: 1 }
        themes:
          type: array
          minItems: 1
          items: { type: string, minLength: 1 }
        min_occurrence: { type: integer, minimum: 1 }
  $defs:
    feedback_record:
      type: object
      additionalProperties: true
      required: [text]
      properties:
        text: { type: string, minLength: 1 }
        rating: { type: number, minimum: 0, maximum: 10 }
        date: { type: string }
        brand: { type: string }
        author: { type: string }
output_schema:
  $schema: "https://json-schema.org/draft/2020-12/schema"
  type: object
  additionalProperties: false
  required:
    - aggregation
    - labeled_feedback
    - competitor_voc_matrix
    - pain_patterns
    - routing
    - summary
    - config_used
  properties:
    aggregation: { type: object }
    labeled_feedback: { type: array, items: { type: object } }
    competitor_voc_matrix: { type: object }
    pain_patterns: { type: array, items: { type: object } }
    routing: { type: object }
    summary: { type: object }
    config_used: { type: object }
runtime:
  allowed_tools: []
  risk_level: low
  side_effects: [none]
  approval_required: false
  network_access: denied
---

# 客户之声分析器

本 Skill 的唯一职责：把零散反馈变成“用户决策旅程 + 可执行动作”。

它不只是统计评论高频词，也不只回答“用户说了什么”。它要回答的是：

**用户在什么阶段、因为哪种具体焦虑、最终选择了谁，或者放弃了谁。**

**默认业务语境**

- 品牌：Momcozy
- 品类：孕产、哺乳、婴儿护理相关
- 主渠道：Amazon、Shopify DTC、社媒与私域触点
- 典型竞品：Elvie、Willow、Medela、Haakaa

> 使用边界：它负责把反馈转成行动，不负责直接写 Listing、不负责直接出设计稿，也不替代市场可行性终审；这些分别交给 `cbec-amazon-listing-expert`、`cbec-ai-product-designer`、`cbec-market-viability-auditor`。

---

## 为什么普通评论分析会同质化

只看 Amazon 评论，会有三个问题：

1. 看见的是已购买者，而不是放弃购买者
2. 看见的是结果抱怨，而不是决策前焦虑
3. 看见的是平台内声音，而不是跨平台心理轨迹

所以本 Skill 默认采用 **跨平台 VoC + 决策旅程重建**，而不是单平台评论统计。

---

## 核心方法论：从“反馈切片”升级为“决策旅程重建”

### 一、采集面必须跨平台

| 来源 | 最适合捕捉什么 | 母婴语境示例 |
|------|------|------|
| Amazon 评论 | 已购买后的真实优缺点 | “吸力不错，但法兰不合适” |
| Amazon Q&A | 购买前犹豫点 | “会不会漏奶”“噪音大吗” |
| Reddit | 对比思维与真实顾虑 | “Should I get Elvie or Momcozy?” |
| TikTok 评论 | 种草前期待与冲动理由 | “这个真的能边上班边泵吗” |
| YouTube 评测评论 | 深度比较后的态度变化 | “看完还是担心清洗麻烦” |
| Facebook 母婴群 | 使用中卡点与群体建议 | “上班后背奶装备怎么选” |
| 客服工单/私域问答 | 品牌特有真实阻碍 | “法兰尺寸怎么选”“某款和另一款区别” |

### 二、分析对象必须覆盖四类人

| 人群 | 为什么重要 |
|------|------|
| 已购买且满意 | 识别已验证价值 |
| 已购买但不满意 | 识别需要修复的系统性缺口 |
| 对比后选了竞品 | 识别流失原因 |
| 还在犹豫未下单 | 识别决策阻断点 |

如果只分析第一类和第二类，得到的还是“售后分析”，不是“增长分析”。

---

## 标准工作流

### 第一步：问题先行，而不是先抓数据

在采集前先写出这次分析要回答的决策问题。

推荐至少覆盖这 4 个：

1. 用户为什么开始搜索这个品类？
2. 用户为什么在最后一步犹豫？
3. 用户为什么选竞品而不是 Momcozy？
4. 用户买完后最容易后悔的是什么？

---

### 第二步：跨平台样本采集

推荐样本结构：

- Amazon 评论：60-120 条
- Amazon Q&A：10-30 条
- Reddit / Facebook / YouTube / TikTok：20-50 条混合
- 若有私域或客服数据：优先纳入

### 采样规则

- 不能只抓 5 星
- 3 星评论优先级很高，因为最容易暴露“差一点成交/差一点满意”的细节
- 记录来源、日期、星级或互动强度
- 明确哪些样本属于竞品，哪些属于 Momcozy，哪些属于泛品类讨论

---

### 第三步：按“决策旅程”标注，而不是只按“情感正负”标注

每条反馈至少标到以下一个阶段：

| 阶段 | 典型问题 | 输出用途 |
|------|------|------|
| 认知触发 | 为什么开始关注 | 用于广告与内容切入 |
| 比较犹豫 | 为什么迟迟不下单 | 用于 Listing 和 FAQ |
| 使用摩擦 | 为什么体验受阻 | 用于改品与客服脚本 |
| 价值确认 | 为什么愿意推荐 | 用于复购与口碑传播 |
| 流失/替代 | 为什么转向别家 | 用于竞品策略与产品迭代 |

同时，再叠加以下标签：

- 用户画像
- 使用场景
- 正面亮点
- 负面痛点
- 未满足期望
- 购买动机
- 放弃理由

---

### 第四步：建立“竞品 VoC 矩阵”

不要只看一个竞品。至少并排放 3 个品牌。

推荐矩阵结构：

| 主题 | Momcozy | Elvie | Willow | 机会判断 |
|------|------|------|------|------|
| 静音 | 被表扬/被吐槽 | 被表扬/被吐槽 | 被表扬/被吐槽 | 是优势、劣势还是可追平项 |
| 法兰适配 | ... | ... | ... | 是否是共性遗憾空间 |
| 清洗复杂度 | ... | ... | ... | 是否存在行业共痛点 |
| 佩戴隐蔽性 | ... | ... | ... | 是否适合做差异化叙事 |

**重点不是“谁更好”，而是找到：**

- 所有竞品都被抱怨，但没人真正解决的问题
- 只有 Momcozy 最有机会解决的问题

---

### 第五步：从洞察自动路由到动作

VoC 的终点不是报告，而是动作分发。

| 洞察类型 | 应路由到哪里 |
|------|------|
| 高频痛点 | `cbec-ai-product-designer` |
| 购买前犹豫点 | `cbec-amazon-listing-expert` |
| 高频原话 | `cbec-amazon-listing-expert` / 广告脚本 |
| 行业共性遗憾空间 | `cbec-market-insight-selector` |
| 品类淘汰信号 | `cbec-market-viability-auditor` |

---

## 输出格式

### 1. 样本说明

```text
分析对象：
涉及品牌：
总样本量：
来源结构：
时间范围：
主要缺口：
```

### 2. 决策旅程摘要

```text
认知触发：
比较犹豫：
最终下单理由：
使用摩擦：
推荐/流失原因：
```

### 3. 竞品 VoC 矩阵

至少列出 3 个品牌，并指出：

- 共性痛点
- Momcozy 现有优势
- Momcozy 暂时缺位
- 值得优先拿下的遗憾空间

### 4. 可执行路由

```text
给 amazon-listing-expert 的文案钩子：
给 ai-product-designer 的设计约束：
给 market-insight-product-selection 的机会判断：
给客服/FAQ 的疑虑化解问题：
```

---

## 示例：穿戴式吸奶器

假设你分析 Momcozy、Elvie、Willow 的跨平台反馈后发现：

- 很多用户买前最大犹豫不是“吸力够不够”，而是“漏不漏、稳不稳、会不会在办公室尴尬”
- 5 星评论里真正让用户传播的不是“参数”，而是“终于不用躲起来泵奶”
- 3 个品牌都被抱怨清洗麻烦，但只有 Momcozy 有机会用配件设计和客服教育降低门槛

那么输出不能停在“静音提及率 22%”，而应该继续推进：

- Listing 优先放大“隐蔽、稳定、可继续生活节奏”
- 设计团队优先处理“法兰适配 + 漏奶焦虑 + 清洗负担”
- 选品团队评估“更低学习成本的穿戴式方案”是否是下一波增长点

---

## 常见错误

| 错误 | 为什么错 |
|------|------|
| 只分析 Amazon 评论 | 会丢失购买前与放弃购买的真实声音 |
| 只做正负面统计 | 无法重建用户决策轨迹 |
| 不区分品牌 | 看不出 Momcozy 的真实差异化窗口 |
| 洞察不回流其他 Skill | 结果会停留在 PPT 层面 |
| 不保留用户原话 | 会失去最珍贵的真实表达素材 |

---

## 速查手册

**最重要的不是“高频词”，而是“关键时刻”。**

**最值钱的不是“满意原因”，而是“为什么差一点没买”。**

**VoC 的终点不是总结，而是路由。**
