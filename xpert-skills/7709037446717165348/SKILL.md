---
name: xpert-7709037446717165348
description: "品类战略规划工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖品类机会识别、市场吸引力评估、能力匹配判断、增长机会分级与投入优先级排序的全链路决策门禁。 触发：识别品类增长机会、品类战略规划工作流、品类经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037446717165348"
  s2: "品类战略规划工作流"
  s3: "识别品类增长机会"
  experts: ["AGT-008", "AGT-007"]
  source: xpert-answer-pack
---
# 识别品类增长机会

> 二级工作流「品类战略规划工作流」· 三级任务「识别品类增长机会」· tid `7709037446717165348` · 隶属专家 AGT-008, AGT-007 · 状态 ready

## 技能说明

品类战略规划工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖品类机会识别、市场吸引力评估、能力匹配判断、增长机会分级与投入优先级排序的全链路决策门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **OP-01多币种汇率锚与30 SKU自下而上聚合准确** — 正确使用USD/CNY=7.10、EUR/CNY=7.80、MXN/CNY=0.41折算原币中位价；自30个SKU明细向上聚合出10品类数据，核验2025_GMV $11,770,040.00（¥83,567,284.00）、YoY +24…
2. **OP-02市场吸引力A维度与S3四分段边界正确** — 按A=ROUND(0.30*S1+0.20*S2+0.20*S3+0.15*S4+0.15*S5,1)计算，正确触发S1封顶100.0（CAT-01）及S3四分段边界（r>2.00归零CAT-02 r=2.0921→S3=0.0；r<0.8…
3. **OP-03能力匹配度B维度与扣税抗压判定正确** — 按B=ROUND(0.30*C1+0.25*C2+0.25*C3+0.20*C4,1)计算，且C2严格基于扣除采购+履约+进口关税的落地净毛利率分档；核验CAT-08税前43.99%但扣22%关税后净毛利21.99%落入C2=40.0，CA…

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

- 本地安装：`cp -r xpert-skills/7709037446717165348 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037446717165348/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
