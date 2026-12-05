---
name: xpert-7709037519275380516
description: "商品可售率管理工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商品在售状态监控、分渠道可售率核算、门店库存差异核验与缺货预警处置的全周期管理。 触发：核验门店库存差异、商品可售率管理工作流、库存运营专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037519275380516"
  s2: "商品可售率管理工作流"
  s3: "核验门店库存差异"
  experts: ["AGT-017", "AGT-020"]
  source: xpert-answer-pack
---
# 核验门店库存差异

> 二级工作流「商品可售率管理工作流」· 三级任务「核验门店库存差异」· tid `7709037519275380516` · 隶属专家 AGT-017, AGT-020 · 状态 ready

## 技能说明

商品可售率管理工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商品在售状态监控、分渠道可售率核算、门店库存差异核验与缺货预警处置的全周期管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **双口径核验与差异计算完整且正确** — 须对附件03的240行门店×SKU快照完成ERP账面与实盘双口径逐行核对：差异数量=账面−实盘、差异金额=差异数量×成本单价、差异率=差异数量÷账面数量全部复算正确；账面金额合计2,591,614.00元、实盘金额合计2,568,203.0…
2. **差异分级正确且闭合** — 按|差异率|=|差异数量|÷账面数量取档：一级差异（≥5%）23行、二级差异（≥2%）28行、三级差异（>0且<2%）17行、无差异172行，四档计数闭合=240行
3. **五类归因汇总、闭合判定与残差列示正确** — 归因流水按店×SKU×五类类型汇总至明细：销售未扣减92、退货未上架90、调拨未入账-95、残损漏报86、系统同步延迟-36；闭合行五类合计=差异数量（230行），不闭合10行列示账务差错残差29件/3,740.00元；五类归因金额合计19…

## 文件地图

| 路径 | 内容 |
|---|---|
| `examples/prompt.txt` | 提示词全文 + 附件清单 |
| `references/task.md` | 任务档案（场景摘要/关键数字） |
| `references/rubric.md` | 评分标准（判分点 × 7 维） |
| `references/golden.md` | 理想执行步骤 + 黄金回复 |
| `references/meta.json` | 结构化元数据 |
| `references/doubao.md` | 豆包实测评级与输出节选 |
| `assets/inputs/` | 输入附件原文件 |
| `assets/deliverables/` | 黄金交付物样例 |

## 安装与复用

本目录是标准 Agent Skill 包（SKILL.md + references/ + assets/）。

- 本地安装：`cp -r xpert-skills/7709037519275380516 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037519275380516/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
