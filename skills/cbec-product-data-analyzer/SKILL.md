---
name: cbec-product-data-analyzer
description: |
  基于产品与市场数据生成深度分析报告，提供面向 Momcozy 的进入决策、情景模拟和优先动作备忘录。当用户提及"Jungle Scout分析"、"Helium 10分析"、"Sorftime分析"、"竞品CSV分析"、"市场规模分析"、"品类深挖"、"选品研判"、"竞争分析"或需要数据驱动的市场决策时使用。
  触发词：Jungle Scout分析、Helium 10分析、Sorftime分析、竞品CSV分析、市场规模分析、品类深挖、选品研判、竞争分析。
  边界：仅限 Momcozy 数据驱动决策；通用 Amazon/Sorftime 类目研究 → da-amazon-sorftime-research，
  多维选品矩阵打分 → pp-product-research-matrix，公司级尽调 → company-research。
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
    data:
      type: array
      items:
        type: object
  required:
  - data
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

# 产品数据深度市场分析

本 Skill 的唯一职责：把产品与市场数据从“数据管线”升级成 **决策备忘录**。

它不只是把搜索量、销量、评论和价格拉下来汇总，而是要进一步回答：

**如果 Momcozy 现在进入，会发生什么；如果换一种价格、切法和渠道，会发生什么。**

**默认业务语境**

- 品牌：Momcozy
- 品类：孕产、哺乳、喂养、外出、护理相关类目
- 主渠道：Amazon US / EU，必要时结合 Shopify DTC 私有数据
- 数据角色：Jungle Scout / Helium 10 / Sorftime / CSV 提供市场原料，Momcozy 业务语境提供决策偏好

> 使用边界：它负责深度数据研判和决策备忘录，不替代 `cbec-market-insight-selector` 的轻量方向扫描，也不替代 `cbec-market-viability-auditor` 的最终进入裁决。
> 当前 `references/reference.md` 记录的是 Jungle Scout 字段对照；其他数据源进入前先完成字段归一化。

---

## 核心升级：从静态描述到情景模拟

普通产品数据报告常见问题：

- 只描述现状
- 大家拿到的 API 数据差不多
- 最后输出相似的结论模板

本 Skill 增加两层：

1. **反事实情景模拟**
2. **Momcozy 私有数据交叉层**

---

## 标准工作流

### 第一步：基础数据采集仍然要做

继续保留：

- 关键词
- 竞品池
- 历史趋势
- 价格带
- 评论与评分
- 供应链线索

但这些只是原料，不是最终价值。

---

### 第二步：先回答 8 个维度，再压成 3 个核心决策问题

八大维度分析之后，强制压缩为以下 3 个问题：

1. 这个市场值得进入吗？
2. 如果进入，Momcozy 应该以什么打法进入？
3. 第一轮最小投入应该放在哪里？

没有压缩成决策问题，报告就仍然只是“资料整合”。

---

### 第三步：加入反事实情景模拟

至少模拟 2-3 个情境，例如：

| 情境 | 要回答什么 |
|------|------|
| 价格更高进入 | 高价是否还能成立，还是会直接失速 |
| 从 DTC 先打 | 是否比 Amazon 先打更合理 |
| 从细分场景切入 | 是否比正面硬碰头部更有效 |

示例：

```text
如果 Momcozy 以 $49.99 而不是 $39.99 进入，会不会因评论门槛和广告成本导致前 6 个月增长明显受阻？
```

---

### 第四步：叠加 Momcozy 私有数据交叉层

如果能拿到内部数据，优先叠加：

- DTC 页面访问与转化
- 复购率
- 退货率
- 客服高频问题
- 社群讨论主题

如果拿不到，也要在报告中明确哪些结论若叠加私有数据会被显著增强或推翻。

---

### 第五步：报告必须改写成“决策备忘录”

`final_report.md` 不应只输出：

- 市场规模
- 竞争格局
- 季节性

还必须新增：

| 模块 | 作用 |
|------|------|
| 执行摘要 | 用 5-10 行说清结论 |
| 情景模拟 | 比较不同进入方式 |
| Momcozy 适配度 | 说明为什么适合/不适合 Momcozy |
| 第一执行动作 | 不是建议，而是下一步动作 |

---

## 推荐输出结构

### 1. 市场结论

```text
市场值得进入吗：
为什么：
最大阻碍：
```

### 2. 情景模拟

| 情景 | 预期结果 | 风险 | 适合 Momcozy 吗 |
|------|------|------|------|
| 更高价切入 | ... | ... | ... |
| DTC 先打 | ... | ... | ... |
| 细分场景切入 | ... | ... | ... |

### 3. Momcozy 私有数据交叉层

```text
若叠加 DTC 数据，最该验证什么：
若叠加客服数据，最该验证什么：
若叠加复购/退货数据，最该验证什么：
```

### 4. 决策备忘录

```text
建议：
不建议做的打法：
建议优先投入的环节：
第一执行动作：
```

### 下游路由约定

- 若结论仍处于方向探索早期，可回到 `cbec-market-insight-selector`
- 若结论已支持进入与否的裁决，转交 `cbec-market-viability-auditor`
- 若结论指出明确的细分场景或产品形态，转交 `cbec-scenario-product-scout` 或 `cbec-ai-product-designer`

---

## 常见错误

| 错误 | 为什么错 |
|------|------|
| 报告只有现状，没有情景模拟 | 无法支持真正决策 |
| 只用 JS 数据，不叠加品牌语境 | 任何卖家拿到的都是同一份结论 |
| 给“建议进入”，但没有第一动作 | 团队无法落地 |
| 把所有维度都写满，却没有优先级 | 读完还是不知道该做什么 |

---

## 速查手册

**数据源负责给原料，不负责给答案。**

**真正有价值的是：如果 Momcozy 现在动手，最应该怎么动。**
