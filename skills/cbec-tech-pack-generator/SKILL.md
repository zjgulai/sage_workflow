---
name: cbec-tech-pack-generator
description: |
  生成可与工厂沟通的 Tech Pack，提前暴露制造风险、装配问题与母婴品类合规关注点。当用户提及"tech pack"、"工艺图"、"技术图纸"、"规格图"、"BOM"、"装配图"或需要产品制造技术文档时使用。
  触发词：tech pack、工艺图、技术图纸、规格图、BOM、装配图。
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
    spec:
      type: object
      additionalProperties: true
  required:
  - spec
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

# 工艺技术包生成器

本 Skill 的唯一职责：把产品资料整理成 **工厂能看、能问、能发现问题** 的技术包。

它不只是“把图片标出来”，而是要多做一层：

**站在工厂工程师和品控视角，提前发现最可能返工、报废或出合规问题的地方。**

---

## 核心方法论：Tech Pack = 图纸 + DFM 审查

Tech Pack 不是美化版说明图。

好的 Tech Pack 必须同时解决：

1. 产品是什么
2. 要怎么做
3. 工厂最可能卡在哪里
4. 母婴合规最可能出问题在哪里

---

## 标准工作流

### 第一步：基础图纸输出

继续保留：

- 三视图
- 制造工艺图
- 装配图 / BOM

但每一部分都要附带 **风险标注位**，而不是只有尺寸和材质。

---

### 第二步：加入 DFM 审查

每次都要补一张“工厂会问你的问题”清单。

### 常见问题示例

| 产品类型 | 工厂会问什么 |
|------|------|
| 注塑件 | 壁厚会不会缩水？扣位会不会脆断？ |
| 硅胶件 | 脱模难不难？颜色批次稳定吗？ |
| 小家电 | 装配公差够不够？跌落后会不会松脱？ |
| 纺织件 | 缝线强度够吗？洗后尺寸变化大吗？ |

如果 Tech Pack 没提前回答这些问题，工厂收到后还是会回头来追问。

---

### 第三步：加入母婴品类风险位

根据产品类别，至少补以下一类：

- 皮肤长期接触风险
- 食品接触材料风险
- 小零件脱落风险
- 尖角 / 勒压 / 卡夹风险
- 电器安全 / 充电 / 发热风险

这一步不替代法务，但必须提醒：

**哪些位置最值得优先让工程、质检、合规一起看。**

---

### 第四步：输出“制造风险摘要”

Tech Pack 交付时，必须单列：

```text
最可能的制造风险：
最容易出错的装配位：
最该优先打样验证的细节：
最该优先确认的合规点：
```

---

## 输出格式

### 1. 图纸部分

- 三视图
- 制造工艺图（如需）
- 装配图 / BOM（如需）

### 2. DFM 审查

| 风险点 | 为什么有风险 | 建议验证方式 |
|------|------|------|
| ... | ... | ... |

### 3. 工厂提问清单

```text
工厂最可能追问：
当前已明确：
当前仍缺：
```

### 4. 母婴合规关注点

```text
适用标准方向：
材料/结构敏感点：
标签或警示要求：
```

---

## 常见错误

| 错误 | 为什么错 |
|------|------|
| 只有尺寸和材质，没有 DFM 审查 | 工厂还是无法顺畅开做 |
| 只出三视图，不写风险点 | 很容易在打样阶段反复返工 |
| 把合规写成通用模板 | 母婴品类最怕忽略具体结构风险 |
| 不站在工厂提问角度检查 | 技术包会停留在“看起来专业” |

---

## 速查手册

**Tech Pack 不只是给设计团队看的，是给工厂排雷的。**

**每张图都该对应一个“最容易出问题的地方”。**

**对母婴品类来说，早发现结构与合规风险，比画得更漂亮更重要。**
