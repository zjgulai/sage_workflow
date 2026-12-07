---
name: cbec-ai-product-designer
description: |
  为 Momcozy 生成围绕真实微时刻、单手交互、隐蔽佩戴的新品概念方案。当用户提及"产品概念设计"、"工业设计方向"、"概念图"、"三档方案"、"产品提案"、"Momcozy新品设计"或需要母婴产品创新设计时使用。
  触发词：产品概念设计、工业设计方向、概念图、三档方案、产品提案、Momcozy新品设计。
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

# AI 产品设计概念提案

本 Skill 的唯一职责：把"一个产品想法"转成 **围绕真实使用微时刻的三套设计概念**。

它不负责开模、工程图、完整合规，也不替代 `cbec-tech-pack-generator`。它负责的是：

**先理解妈妈在什么瞬间被卡住，再决定产品应该长成什么样。**

---

## 核心方法论：Day in the Life 微时刻映射

不要先想功能表。先画出用户一天里最关键的几个时刻。

### 典型微时刻

| 微时刻 | 常见约束 |
|------|------|
| 凌晨 3 点夜奶 | 光线差、疲惫、不能吵醒宝宝 |
| 通勤路上 | 单手操作、收纳有限、时间碎片化 |
| 公司卫生间/母婴室 | 空间小、隐私焦虑、操作要快 |
| 外出带娃 | 配件不能太多、清洁条件有限 |
| 第一次上手 | 学习成本不能高、说明不能复杂 |

如果设计概念不能映射到这些时刻，它只是纸面方案，不是好产品。

---

## Momcozy 设计约束

每个方案都必须同时考虑：

1. **用户约束**：单手操作、低注意力、低容错
2. **交互约束**：不用看说明也能理解的按钮/反馈逻辑
3. **品牌约束**：是否能复用 Momcozy 现有供应链、配件体系、质检经验

---

## 三档方案不再按"功能多少"区分，而按"覆盖哪些微时刻组合"区分

| 档位 | 核心逻辑 |
|------|------|
| Entry | 解决最核心、最高频、最容易成交的基础时刻 |
| Premium | 解决更多跨场景切换和体验升级问题 |
| Innovative | 重新定义某个关键时刻的使用方式或产品结构 |

这样做的结果是，三档不是"同一台机器加减功能"，而是"服务不同生活节奏"。

---

## 标准工作流

### 第一步：需求摘要

明确：

- 产品类型
- 核心人群
- 主要场景
- 价格带
- 硬约束

并额外补一项：

**最想解决的那个具体时刻是什么？**

---

### 第二步：微时刻地图

至少列出 3-5 个关键时刻，并按重要度排序。

每个时刻写清：

- 她当时在做什么
- 她最烦什么
- 她最怕什么出错
- 如果顺利解决，她会获得什么情绪回报

---

### 第三步：交互设计约束

每个概念都要回答以下问题：

| 问题 | 示例 |
|------|------|
| 能否单手完成关键动作？ | 开启、拆卸、收纳、清洗 |
| 半夜不用盯屏幕能不能用？ | 触觉、声音、灯光反馈 |
| 是否适合哺乳衣、通勤包、妈咪包等真实载体？ | 尺寸、曲线、重量分布 |
| 容易出错的地方是什么？ | 法兰、盖合、扣件、密封、误触 |

---

### 第四步：输出三套概念

每套概念必须包含：

- 标题
- 核心服务时刻
- 设计逻辑
- 关键结构/交互特征
- 与 Momcozy 现有能力的匹配度
- Hero 图或视觉描述

### 示例

| 档位 | 不该只是这样 | 应该这样想 |
|------|------|------|
| Entry | 减掉功能的低配版 | 专注解决最痛的 1-2 个时刻 |
| Premium | 多一个 App | 让跨场景切换更顺滑 |
| Innovative | 外观更怪一点 | 重新定义某个操作流程 |

---

### 第五步：Momcozy 品牌能力矩阵（统一 5 项）

每个方案都要按统一口径评估：

| 维度 | 高/中/低 | 说明 |
|------|------|------|
| 用户交叉销售潜力 | ... | 现有用户会不会自然购买 |
| 供应链复用能力 | ... | 材料、工艺、配件、供应商能否迁移 |
| Amazon 承接能力 | ... | 是否适合站内搜索和转化逻辑 |
| DTC 内容承接能力 | ... | 是否适合讲故事、做套系、做复购 |
| 社群洞察支撑度 | ... | 社群/客服里是否已有明确需求线索 |

如果一个概念很好看，但匹配度很低，必须明确标注。

---

## 输出格式

```markdown
## 需求摘要
...

## 微时刻地图
1. ...
2. ...

## 方案 A｜Entry
- 核心服务时刻：
- 设计逻辑：
- 关键交互：
- 匹配度：

## 方案 B｜Premium
...

## 方案 C｜Innovative
...

## 三方案对比
| 维度 | A | B | C |
|------|---|---|---|

## 主推建议
...
```

---

## 常见错误

| 错误 | 为什么错 |
|------|------|
| 先列功能，再找场景 | 设计会失去真实使用逻辑 |
| 三档只是加减配置 | 无法形成真正差异化 |
| 不看单手/夜间/隐私约束 | 母婴场景里会直接影响体验 |
| 完全不看品牌供应链能力 | 容易做出漂亮但落不了地的方案 |

---

## 速查手册

**先看时刻，再定结构。**

**先看操作摩擦，再定交互。**

**先看 Momcozy 能不能做稳，再决定要不要做酷。**
