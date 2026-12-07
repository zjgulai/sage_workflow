---
name: cbec-market-insight-selector
description: |
  为 Momcozy 在 Amazon 与 Shopify DTC 之间做新品方向判断，考虑品牌协同、复购潜力、渠道打法和竞争空白。当用户提及"选品"、"市场洞察"、"市场机会"、"产品方向"、"新品规划"或需要战略级选品决策时使用。
  触发词：选品、市场洞察、市场机会、产品方向、新品规划、趋势判断、
  候选方向对比、先做哪个、方向优先级、品类选择判断、
  值不值得做、先从哪切入、DTC 还是 Amazon、新品方向评估。
  不适用：书籍/内容论证与精读评估（→ com-knowledge-extractor）。
  边界：仅限 Momcozy 在 Amazon/DTC 的新品方向判断；通用选品矩阵 → pp-product-research-matrix，
  Sorftime 类目数据研究 → da-amazon-sorftime-research，GTM/上市策略 → gtm-gtm-strategy-planner。
version: "1.0.0"
complexity: "complex"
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
    evidence:
      type: object
      additionalProperties: true
  required:
  - evidence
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

# 市场洞察与选品决策

本 Skill 的唯一职责：帮助 Momcozy 判断“这个方向值不值得做，以及应该按什么模式做”。

它不是纯调研报告生成器，也不是财务或合规终审。它要完成的是：

**把一个候选方向，从“看起来有需求”推进到“是否适合 Momcozy 进入，以及适合在哪个渠道先打”。**

**默认业务语境**

- 品牌：Momcozy
- 品类：孕产、哺乳、喂养、出行与婴儿护理周边
- 主渠道：Amazon US / EU、Shopify DTC
- 典型竞品：Elvie、Willow、Medela、Haakaa、KeaBabies

> 使用边界：它负责“方向判断和渠道打法选择”，不替代 `cbec-market-viability-auditor` 的进入裁决，不替代 `cbec-amazon-listing-expert` 的转化表达，也不替代 `cbec-customer-voice-analyzer` 的原始反馈重建。

---

## 为什么通用打分卡不够

普通选品工具容易把所有卖家带去同一个方向，因为它们主要看：

- 搜索量
- 竞品销量
- 评论量
- 趋势曲线

这些指标只能回答“市场热不热”，不能回答“Momcozy 做会不会更有胜算”。

所以本 Skill 增加两个默认前提：

1. **品牌协同优先于短期热度**
2. **Amazon 与 DTC 必须分开看打法**

---

## 双模式决策框架

根据任务目的，先判断走哪种模式：

| 模式 | 适合什么问题 | 输出重点 |
|------|------|------|
| 快速假设验证 | “这个方向值不值得继续看？” | 最小证据集、48 小时内结论、关键缺口 |
| 战略品类布局 | “这是不是 Momcozy 接下来 12 个月值得押的方向？” | 品类协同、LTV、品牌壁垒、渠道分工 |

如果用户没指定，默认先做快速假设验证；一旦发现高度协同，再升级到战略品类布局。

---

## 核心判断公式

不要只问“能不能卖”，而要同时问 5 件事：

| 维度 | 核心问题 |
|------|------|
| 需求真实度 | 这个问题是否真的存在，且不是伪需求？ |
| VoC 强度 | 用户是否在明确表达痛点、愿望或替代行为？ |
| 品牌协同度 | Momcozy 是否有现成用户、内容、供应链或心智可以迁移？ |
| 渠道匹配度 | Amazon 与 DTC 各自适不适合承接这个方向？ |
| 生命周期位置 | 现在进入，12 个月后是放大优势，还是卷入更惨竞争？ |

---

## Momcozy 品牌能力矩阵

每个候选方向都必须额外评估这 5 个品牌资产维度：

| 品牌资产 | 问题 |
|------|------|
| 用户基数与交叉销售 | 现有用户是否会自然延伸到这个新品类？ |
| 供应链复用 | 现有材料、工艺、模具、供应商是否可迁移？ |
| Amazon 站内积累 | 是否能借助已有类目认知、评价习惯或广告经验？ |
| DTC 内容能力 | 是否能讲故事、做教育、做 bundle、做复购？ |
| 社群洞察 | 社群里是否已经反复出现相关需求或抱怨？ |

如果 5 项里几乎没有一项成立，即使市场很热，也应谨慎。

---

## 标准工作流

### 第一步：定义机会命题

先把候选方向写成一句完整命题：

```text
为哪类人
解决什么未满足问题
在什么场景下
通过什么产品形态
由哪个渠道优先验证
```

示例：

```text
为需要外出喂养的新手妈妈，提供更易收纳的便携温奶解决方案，优先在 Shopify DTC 用内容种草验证，再判断 Amazon 搜索承接价值。
```

---

### 第二步：最小证据三角

每个候选至少要有 3 类证据：

1. **需求证据**：搜索、内容热度、话题增长、站内行为
2. **商业证据**：价位带、销量 proxy、供给密度、榜单表现
3. **VoC 证据**：用户抱怨、愿望、替代行为、跨平台原话

没有三角，只能给 `Cautious` 或 `No-Go`。

---

### 第三步：区分 Amazon 机会 与 DTC 机会

同一个方向，在两个渠道里的价值可能完全不同。

| 维度 | Amazon 更看重 | DTC 更看重 |
|------|------|------|
| 流量入口 | 搜索与类目意图 | 内容、社媒、教育、社群 |
| 竞争方式 | 关键词、转化率、评价密度 | 故事、信任、品牌套系 |
| 适合产品 | 明确问题、强搜索意图、易对比 | 可教育、可场景化、可复购 |
| 风险 | 红海关键词太贵、评论壁垒重 | 教育成本高、转化周期长 |

输出时必须分开写：

- Amazon 版机会判断
- DTC 版机会判断

---

### 第四步：打分权重不再通用，而是锚定 Momcozy 战略

默认权重如下：

| 维度 | 权重 |
|------|------|
| 品牌协同度 | 30% |
| VoC 强度 | 25% |
| 需求动能 | 20% |
| 渠道匹配度 | 15% |
| 生命周期位置 | 10% |

这样设置的原因是：

- Momcozy 不是白牌冲单型卖家
- 更应该追求复购、交叉销售、品类壁垒
- 不该只因为某个关键词热就跟进

---

### 第五步：给出“不是所有人都适合做，但 Momcozy 适不适合做”的结论

推荐使用四类结论，而不是简单三选一：

| 结论 | 含义 |
|------|------|
| 战略进攻 | 市场成立，且只有 Momcozy 更容易做成 |
| 选择性进入 | 市场成立，但要限定渠道、价位或切入场景 |
| 保留观察 | 有信号，但还缺关键证据或进入时点未到 |
| 放弃 | 市场虽在，但不适合 Momcozy 当前能力或战略 |

---

## 输出格式

### 1. 机会命题

```text
候选方向：
目标用户：
核心未满足问题：
首选渠道：
为什么与 Momcozy 有关：
```

### 2. 三角证据

```text
需求证据：
商业证据：
VoC 证据：
主要缺口：
```

### 3. Momcozy 品牌能力匹配

| 维度 | 结论 | 理由 |
|------|------|------|
| 用户交叉销售 | 高/中/低 | ... |
| 供应链复用 | 高/中/低 | ... |
| Amazon 承接 | 高/中/低 | ... |
| DTC 内容承接 | 高/中/低 | ... |
| 社群需求基础 | 高/中/低 | ... |

### 4. 渠道双版本建议

```text
Amazon 版：适合/不适合，原因，建议先打的关键词或切口
DTC 版：适合/不适合，原因，建议先讲的故事或场景
```

### 5. 最终结论

```text
结论：
进入理由：
不进入风险：
第一执行动作：
```

### 下游路由约定

- 当方向已明确但还需进入/放弃裁决时，转交 `cbec-market-viability-auditor`
- 当机会来自用户原话或犹豫点时，回流 `cbec-customer-voice-analyzer`
- 当方向已经成立并需定义 Amazon 转化表达时，转交 `cbec-amazon-listing-expert`

---

## 示例：便携温奶方向

如果市场热度存在，但更强信号来自“出门喂养焦虑”“通勤喂奶不方便”“奶温控制不稳定”等场景，那么结论不应只是“温奶器市场增长”。

应该继续判断：

- Amazon 上是否已经被通用低价产品占满
- DTC 是否更适合从“外出喂养套系”切入
- Momcozy 是否能把它和现有喂养、妈咪包、泵奶场景打成 bundle
- 这个方向是否能提升 LTV，而不是只增加一次性订单

---

## 常见错误

| 错误 | 为什么错 |
|------|------|
| 只看搜索量和销量 | 看不到 Momcozy 是否真的有进入优势 |
| Amazon 和 DTC 混成一个结论 | 会导致动作层面失真 |
| 没有品牌协同维度 | 很容易跟进看似热门、实则低壁垒方向 |
| 不写第一执行动作 | 结果只停留在“建议做” |
| 忽略 12 个月后的竞争格局 | 会把短期机会误判成长期机会 |

---

## 速查手册

**热度不等于适合。**

**能卖不等于值得 Momcozy 做。**

**选品要看渠道承接、品牌协同、复购结构，而不只是今天的需求曲线。**
