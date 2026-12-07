---
name: company-research
description: |
  Use when the user needs company-level research, due diligence, funding or valuation checks, investor/BD preparation, source-backed company profiles, or fact-checked analysis of a named company.
  中文触发：公司调研、尽职调查、融资历史、估值、团队背景、公司画像、
  BD 合作方调查、投资前尽调、带置信度评估的公司报告、负面信息排查、
  潜在合作方公司调研。不适用：产品选品、市场进入 Go/No-Go、Amazon 类目研究、
  SEO 竞品研究、常规竞品矩阵、供应商准入评估（→ scm-supplier-evaluator）。
version: "0.1.0"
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

# Company Research

## 单一职责

本 Skill 只负责把一个公司级研究问题转化为可追溯、可交叉验证、带置信度和洞察的公司研究报告。

它不负责产品选品、类目机会判断、SEO 竞品分析、Amazon 站内调研、市场进入裁决或实时价格监控。

## 使用边界

适用于：

- 单家公司画像、融资、估值、团队、风险和近期动态调研
- BD、投资初筛、战略合作、竞品公司深挖前的信息准备
- 需要引用来源、source tier、confidence、Notes 和反向观点的调研
- 需要从 L1 概览升级到 L2/L3/L4 深度的任务

不适用于：

- 多个商品或品类的选品矩阵，使用 `pp-product-research-matrix`
- Momcozy 新品方向进入裁决，使用 `cbec-market-viability-auditor`
- 通用竞品对比卡片，使用 `pp-competitor-intelligence`
- Amazon 类目数据分析，使用 `da-amazon-sorftime-research`
- SEO 竞争情报，使用 `seo-competitor-analyzer`

## 工作流

每次执行按 `references/workflow.md` 走七步闭环：

1. 澄清研究对象、目标、时效和深度等级。
2. 生成中文、英文、本地语言 × 公司画像、财务融资、竞争市场、风险负面的查询矩阵。
3. 分层搜索广度源、权威源和时效源。
4. 按 source tier 筛掉低质量来源。
5. 按字段模板提取事实、来源、原文片段和置信度。
6. 对关键事实交叉验证，并输出事实到影响的洞察链。
7. 用自审清单检查后按输出模板交付。

## 强制输出

- Executive Summary，回答“它是谁 / 当前状态 / 为什么现在值得关注”。
- Results，按字段表输出 value、source、tier、quote、confidence。
- Analysis，按目标深度选择 SWOT、Five Forces、BMC、PEST 或 value chain。
- Insights，每条使用“事实 -> 推理 -> 结论 -> 影响”。
- Sources，列出可追溯引用和 source tier。
- Notes，列出冲突、缺口、反向观点和二次核实项。

## 质量门槛

- 关键事实至少 2 个独立来源；若无法满足，必须降置信度并写入 Notes。
- L2 以上必须包含风险/负面查询，不能只采正面材料。
- T4 来源只能作为线索，不能单独支撑结论。
- 输出前必须按 `references/self-review.md` 自审。
- 发布前已通过 `tests/red-cases.md` 的压力场景；后续拓宽触发边界时必须补充对应 RED case。

## 配套文件

- `references/workflow.md`
- `references/source-and-depth-rules.md`
- `references/output-template.md`
- `references/duplicate-map.md`
- `references/self-review.md`
- `examples/l2-company-profile-example.md`
- `tests/red-cases.md`
