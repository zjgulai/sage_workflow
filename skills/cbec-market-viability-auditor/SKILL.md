---
name: cbec-market-viability-auditor
description: |
  判断新品方向是否值得 Momcozy 进入，在风险、利润、品类生命周期和品牌能力匹配之间做严格裁决。当用户提及"可行性分析"、"Go/No-Go"、"风险筛查"、"市场可行性"、"产品评估"或需要投资决策判断时使用。
  触发词：可行性分析、Go/No-Go、风险筛查、市场可行性、产品评估。
  边界：仅限 Momcozy 新品进入裁决；通用可行性/选品矩阵 → pp-product-research-matrix，
  类目数据深挖 → da-amazon-sorftime-research、书籍论证评估 → com-knowledge-extractor。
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

# 市场可行性逻辑审计

本 Skill 的唯一职责：做 **进入前裁决**。

它不负责完整市场报告，不负责 Listing，不负责广告，也不负责设计方案。它只回答：

**这个方向现在值不值得 Momcozy 进入，如果进入，是普通机会还是 Momcozy 的专属机会。**

**默认业务语境**

- 品牌：Momcozy
- 品类：孕产、哺乳、喂养、外出与婴儿护理相关
- 主渠道：Amazon US / EU、Shopify DTC
- 典型竞品：Elvie、Willow、Medela、Haakaa、KeaBabies

---

## 为什么传统可行性判断会误导

很多“可行性分析”只看四件事：

- 搜索量
- 评论量
- 价格带
- 毛利率

这套逻辑会把所有卖家筛到同一个赛道里。

本 Skill 增加两个更关键的问题：

1. **Momcozy 在这个方向上是否有不公平优势？**
2. **今天看起来成立，12 个月后还成立吗？**

---

## 核心判断框架：风险 x 品牌匹配 x 生命周期

每次判断都分三层：

| 层级 | 要回答的问题 |
|------|------|
| 风险层 | 有没有足以否决的合规、售后、复杂度、履约风险？ |
| 品牌层 | 即使市场可做，Momcozy 做有没有明显优势？ |
| 时间层 | 现在进入，12 个月后会不会变成更难打的红海？ |

如果只做前两层，不做时间层，结论往往会过于乐观。

---

## Momcozy 品牌能力矩阵（统一 5 项）

每个方向都要做这张表：

| 维度 | 问题 |
|------|------|
| 用户交叉销售潜力 | 现有 Momcozy 用户是否自然延伸到这个需求？ |
| 供应链复用能力 | 现有材料、工艺、供应商、品控能力是否可复用？ |
| Amazon 承接能力 | 是否与当前站内心智和转化习惯接近？ |
| DTC 内容承接能力 | 现有品牌内容与教育体系能否承接？ |
| 社群洞察支撑度 | 社群或客服里是否已出现相关需求线索？ |

如果这 5 项大多为空，说明这可能是“市场机会”，但不是“Momcozy 机会”。

---

## 标准工作流

### 第一步：风险硬筛

先看有没有硬风险，不要一上来就算利润。

| 风险 | 判断重点 |
|------|------|
| 合规重负 | 是否涉及儿童入口、长期皮肤接触、电器、安全宣称 |
| 电子复杂度 | 是否显著提高售后、退货、认证压力 |
| 履约压力 | 体积、重量、易碎、头程与仓储成本 |
| 品牌压制 | 是否已有强品牌形成高心智壁垒 |
| 类目受限 | 平台限制、审批、敏感词与宣称风险 |
| 质量容错低 | 一旦出问题是否会快速引爆差评或舆情 |

若出现明显硬否决，优先给出 `放弃` 或 `待补关键验证`，而不是继续美化机会。

---

### 第二步：市场门槛校验

在风险可控前提下，才看交易与需求门槛。

建议至少校验：

- 搜索或内容需求是否真实存在
- 腰部卖家是否能跑出基本销量
- 价格带是否能覆盖履约与推广成本
- 竞品评论与品牌壁垒是否已高到不适合新进入者

### 重要规则

- 数据必须注明来源与站点
- 缺失就写“待验证”
- 禁止因为“看起来像趋势”就默认市场成立

---

### 第三步：利润不是只算毛利，而要算抗压能力

除了粗利润，还要问：

1. 广告贵一点，还赚钱吗？
2. 退货率高一点，还赚钱吗？
3. 客服成本和配件损耗加进去，还赚钱吗？

如果一个方向只能在“所有假设都完美成立”时才赚钱，它就不叫可行。

---

### 第四步：12 个月生命周期定位

本步骤是差异化关键。

不是只判断“今天能不能进”，而是判断：

| 问题 | 说明 |
|------|------|
| 竞争者会不会快速复制？ | 越容易复制，窗口越短 |
| 品类是在上升、成熟还是过热？ | 不同阶段适合不同打法 |
| 用户需求是在放大，还是只是短期内容热度？ | 防止追热点 |
| Momcozy 进入后能否形成组合优势？ | 决定长期价值 |

---

### 第五步：四象限裁决

不用简单 Go / Further Research / Reject，而是用更适合品牌决策的四象限：

| 象限 | 含义 |
|------|------|
| 大家都能做，Momcozy 也能做 | 红海型机会，谨慎进入 |
| 只有 Momcozy 更容易做 | 优先进攻型机会 |
| Momcozy 有优势，但市场太小或时点不佳 | 保留观察 |
| Momcozy 没优势，且风险高 | 放弃 |

---

## 输出格式

### 1. 一句话裁决

```text
结论：
所属四象限：
一句话原因：
```

### 2. 风险硬筛表

| 维度 | 结果 | 说明 |
|------|------|------|
| 合规 | 通过/待补/否决 | ... |
| 履约 | 通过/待补/否决 | ... |
| 品牌压制 | 通过/待补/否决 | ... |
| 售后复杂度 | 通过/待补/否决 | ... |

### 3. 品牌资产匹配

| 维度 | 高/中/低 | 说明 |
|------|------|------|
| 用户交叉销售潜力 | ... | ... |
| 供应链复用能力 | ... | ... |
| Amazon 承接能力 | ... | ... |
| DTC 内容承接能力 | ... | ... |
| 社群洞察支撑度 | ... | ... |

### 4. 12 个月判断

```text
未来 12 个月的竞争走向：
最可能恶化的维度：
Momcozy 若进入应抢占的时间窗口：
```

### 5. 下一步动作

```text
立即推进：
必须补的数据：
必须确认的合规项：
如果不做，替代方向是什么：
```

### 下游路由约定

- 当方向仍在开放探索阶段时，优先回到 `cbec-market-insight-selector`
- 当裁决依赖用户痛点和犹豫证据时，补充 `cbec-customer-voice-analyzer`
- 当判断为可进入且需要定义产品形态时，转交 `cbec-ai-product-designer`

---

## 示例：便携式温奶器

正确输出不应只是：

```text
搜索量过线，价格带可做，建议 Go
```

而应该继续判断：

- 这是不是内容平台先热、搜索平台后热的方向
- 是否更适合从 DTC 的“外出喂养场景”切入，而不是先上 Amazon 卷关键词
- Momcozy 是否能借现有喂养、妈咪包、泵奶用户做交叉销售
- 低价供给是否会在 6-12 个月内迅速挤压利润

---

## 常见错误

| 错误 | 为什么错 |
|------|------|
| 只看门槛值，不看品牌迁移 | 会筛出大家都能做的方向 |
| 只看今天，不看 12 个月后 | 会追逐短期热点 |
| 毛利勉强够就判可行 | 抗风险能力太弱 |
| 合规不清也默认可以做 | 母婴品类会放大风险 |
| 把“市场机会”误判成“Momcozy 机会” | 战略上会很伤 |

---

## 速查手册

**先问能不能做，再问该不该 Momcozy 做。**

**先看风险，再看利润。**

**先看品牌迁移，再看市场热度。**
