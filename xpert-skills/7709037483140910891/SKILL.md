---
name: xpert-7709037483140910891
description: "经营损益分析工作流是「财务与经营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖从多源经营数据归集、口径统一、成本费用分摊到分层损益拆解与经营建议输出的完整分析链路。 触发：拆分商品经营损益、经营损益分析工作流、财务分析师"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037483140910891"
  s2: "经营损益分析工作流"
  s3: "拆分商品经营损益"
  experts: ["AGT-003", "AGT-041"]
  source: xpert-answer-pack
---
# 拆分商品经营损益

> 二级工作流「经营损益分析工作流」· 三级任务「拆分商品经营损益」· tid `7709037483140910891` · 隶属专家 AGT-003, AGT-041 · 状态 ready

## 技能说明

经营损益分析工作流是「财务与经营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖从多源经营数据归集、口径统一、成本费用分摊到分层损益拆解与经营建议输出的完整分析链路。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **损益口径建立完整且正确** — 须按营业成本=采购成本+头程物流、变动费用4池、期间费用2池、边际贡献=毛利-变动费用、经营利润=边际贡献-期间费用的口径逐级拆解
2. **6费用池动因分摊正确** — PO1按包裹体积、PO2/PO3按销售额、PO4/PO5按订单行数、PO6按销量分摊，ROUND到分+尾差归最大基数单元
3. **SKU×渠道损益明细120行完整** — 24SKU×5渠道=120个单元，每行含销量/销售额/成本/6池费用/毛利/边际贡献/经营利润/4项比率/2项判定标记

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

- 本地安装：`cp -r xpert-skills/7709037483140910891 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037483140910891/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
