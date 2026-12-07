---
name: cbec-trend-timing-analyzer
description: |
  判断品类或子趋势应该立即进入、延后观察还是避免跟进，结合公开趋势与 Momcozy 私有先行指标。当用户提及"趋势阶段"、"入场时机"、"生命周期"、"什么时候进入"、"趋势分析"或需要时机判断决策时使用。
  触发词：趋势阶段、入场时机、生命周期、什么时候进入、趋势分析、
  Google Trends、趋势窗口、入场窗口、时机判断、先行指标、生命周期阶段。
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
    signals:
      type: string
      minLength: 1
    input:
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
  risk_level: low
  side_effects:
  - local_file_write
  approval_required: true
  network_access: denied
---

# 趋势阶段与入场时机分析器

本 Skill 的唯一职责：判断 **现在是不是正确时点**。

它不是单纯看 Google Trends 的工具，而是要把：

- 公开趋势信号
- 私有先行指标
- 竞品动作

三类信息合在一起，告诉 Momcozy：

**该追、该等、还是该绕开。**

---

## 核心原则：公开信号只能告诉你“大家都看见了什么”

Google Trends、Amazon BSR、TikTok 热门标签都很有用，但它们属于公开信号。

真正更有价值的是：

- DTC 某类页面访问突然上升，但转化不高
- 客服里同类问题突然增多
- 社群里开始出现某个新场景词
- 竞品开始招聘某类产品经理、申请专利、加大某类广告

所以本 Skill 默认区分两层：

| 层级 | 意义 |
|------|------|
| 公开趋势 | 所有人都能看到的市场变化 |
| 私有先行指标 | 更早、更贴近 Momcozy 决策的变化 |

---

## 标准工作流

### 第一步：界定分析对象

不要只写大品类，尽量具体到“子趋势组合”。

例如不要只写：

- wearable breast pump

而要进一步细化为：

- wearable + hospital-grade suction
- wearable + quiet night use
- wearable + budget

因为真正的时机判断，往往发生在子组合，而不是整个大品类。

---

### 第二步：拆分公开趋势与私有先行指标

| 类型 | 关注什么 |
|------|------|
| 公开趋势 | 搜索热度、榜单、新品数量、广告同质化程度 |
| 私有先行指标 | DTC 页面访问、加购、客服问答、社群讨论、复购/退货变化 |

如果拿不到私有数据，也要明确写“当前仅基于公开信号判断，先行指标待补”。

---

### 第三步：加入竞品动作信号

不要只看需求，也要看竞争者在不在提前布局。

推荐观察：

- 是否有新专利或新品预热
- 是否有招聘动作表明进入新品类
- 广告话术是否开始转向某个新场景
- A+ 页面或 DTC 首页是否开始集中讲某种新价值

这些信号常常比搜索量更早。

---

### 第四步：阶段判断不只看“大盘”，还看“微趋势”

推荐用三层判断：

| 层级 | 问题 |
|------|------|
| 品类层 | 整个品类是在增长、平台还是衰退？ |
| 子趋势层 | 哪个功能、场景、价格带正在变化？ |
| 渠道层 | Amazon 与 DTC 对这个趋势的承接是否同步？ |

这样可以避免把“某个子需求正在起势”误判为“整个品类还在增长”。

---

### 第五步：形成时机结论

结论建议分为：

| 结论 | 含义 |
|------|------|
| 立即试探 | 早期信号已出现，适合低成本验证 |
| 结构性跟进 | 大盘一般，但某个子趋势适合 Momcozy 切入 |
| 延后观察 | 信号有，但时机未成熟或需更多私有指标确认 |
| 避免跟进 | 已高度同质化或竞争者领先太多 |

### 下游路由约定

若识别到：

- 新场景微趋势正在起势，优先交给 `cbec-scenario-product-scout`
- 某个细分方向窗口明确，交给 `cbec-market-insight-selector`
- 某个趋势已转化为具体购买犹豫或表达方式，可回流 `cbec-amazon-listing-expert`

---

## 输出格式

### 1. 分析对象

```text
品类：
子趋势组合：
市场：
渠道：
```

### 2. 信号拆解

```text
公开趋势：
私有先行指标：
竞品动作信号：
```

### 3. 阶段判断

| 层级 | 判断 | 说明 |
|------|------|------|
| 品类层 | ... | ... |
| 子趋势层 | ... | ... |
| Amazon 层 | ... | ... |
| DTC 层 | ... | ... |

### 4. 时机建议

```text
结论：
为什么现在是/不是窗口：
更适合从哪个渠道试：
下一步最小验证动作：
```

---

## 常见错误

| 错误 | 为什么错 |
|------|------|
| 只看 Google Trends | 公开信号太晚，大家都看得到 |
| 只看大品类，不看子趋势 | 会错过真正还在增长的细分组合 |
| 不看竞品动作 | 可能等信号明显时，竞争者已先发 |
| Amazon 与 DTC 只给一个结论 | 两个渠道的承接节奏经常不一致 |

---

## 速查手册

**先分大盘和子趋势。**

**先看私有信号，再看公开确认。**

**真正好的时机，不是“大家都知道很热”的时候。**
