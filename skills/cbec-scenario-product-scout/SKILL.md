---
name: cbec-scenario-product-scout
description: |
  从真实生活场景、身份迁移和反直觉时刻中发现 Momcozy 新产品机会。当用户提及"场景选品"、"产品发现"、"场景机会"、"礼品机会"、"生活方式场景"或需要创新产品机会探索时使用。
  触发词：场景选品、产品发现、场景机会、礼品机会、生活方式场景。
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

# 场景驱动选品侦察

本 Skill 的唯一职责：找出 **用户在什么生活瞬间最容易出现新需求**，并把这些瞬间转成可验证的产品方向。

它不是传统的“节日选品表”。它更重视：

- 反直觉场景
- 身份变化节点
- 与 Momcozy 现有产品的自然协同

---

## 核心方法论：不是从“妈妈需要什么”出发，而是从“妈妈在做什么被母婴身份改变了”出发

这类问题更容易找到新机会：

- 新妈妈第一次重返办公室
- 第一次单独带娃出门
- 第一次恢复运动
- 断奶后的生活切换
- 从孕期进入产后护理阶段

这些时刻表面上不一定像“母婴需求”，但往往最容易长出新产品机会。

---

## 标准工作流

### 第一步：先选身份迁移节点

不要先选产品，先选人所处的阶段变化。

推荐阶段：

| 阶段迁移 | 常见机会来源 |
|------|------|
| 孕期 → 产后 | 身体恢复、准备不足、工具切换 |
| 产后 → 哺乳稳定期 | 效率、舒适、自由度 |
| 哺乳期 → 重返工作 | 通勤、隐私、时间碎片 |
| 哺乳期 → 断奶期 | 新生活习惯、情绪与身体调整 |
| 新生儿期 → 外出活动增加 | 收纳、移动喂养、装备组织 |

---

### 第二步：找反直觉场景

不是只找“喂奶、哄睡、收纳”这些显性母婴场景，而要找：

**看起来与母婴无关，但其实被母婴身份强烈影响的时刻。**

例如：

- 瑜伽课上的漏奶焦虑
- 返工第一周的泵奶时间管理
- 第一次坐飞机或长途自驾
- 宝妈社交活动中的着装与隐私

这些场景更容易形成差异化，而不是通用货架竞争。

---

### 第三步：写 3 个场景机会，而不是 3 个产品

每个机会必须先写成：

```text
谁
在什么时刻
因为哪种具体摩擦
产生了什么新的购买动机
```

再往下推产品方向。

---

### 第四步：Momcozy 品牌能力矩阵（统一 5 项）

每个机会都要用统一口径回答：

| 维度 | 问题 |
|------|------|
| 用户交叉销售潜力 | 现有 Momcozy 用户会不会自然延伸到这里 |
| 供应链复用能力 | 现有材料、工艺、套装体系能否复用 |
| Amazon 承接能力 | 这个机会是否适合站内搜索型购买 |
| DTC 内容承接能力 | 这个机会是否适合讲故事、做内容和 bundle |
| 社群洞察支撑度 | 社群、客服、评论里是否已有前置信号 |

如果场景很新，但与品牌完全割裂，应降低优先级。

---

### 第五步：给出推荐方向与验证动作

最终只能主推 1 个方向，并明确：

- 为什么这个时刻值得优先做
- 为什么对 Momcozy 更适合
- 应该先在哪个渠道验证
- 第一轮最小验证动作是什么

---

## 输出格式

### 1. 身份迁移节点

```text
当前阶段：
下一个阶段：
这个迁移为什么重要：
```

### 2. 反直觉场景

```text
场景名称：
具体摩擦：
购买动机：
```

### 3. 三个场景机会

```text
机会 1：
适合渠道：
与 Momcozy 的协同：

机会 2：
...

机会 3：
...
```

### 4. 主推方向

```text
推荐方向：
推荐理由：
适合 Amazon 还是 DTC：
第一验证动作：
```

---

## 常见错误

| 错误 | 为什么错 |
|------|------|
| 一上来就列产品 | 容易落回红海常规品类 |
| 只围绕节日 | 节日是放大量，不一定是源头需求 |
| 不看身份迁移 | 很难找到真正的新场景 |
| 不看品牌协同 | 机会可能真实，但不一定适合 Momcozy |

---

## 速查手册

**先找生活变化，再找产品。**

**先找隐藏摩擦，再找表面需求。**

**真正的新机会，常常藏在“看起来不像母婴”的时刻里。**
