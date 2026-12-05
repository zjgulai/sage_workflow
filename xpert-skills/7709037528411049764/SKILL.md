---
name: xpert-7709037528411049764
description: "门店日常经营工作流是「门店运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖门店商品可售率监控、销售目标达成、运营任务调整、经营异常识别与整改的全周期经营管理。 触发：识别门店经营异常、门店日常经营工作流、门店运营经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037528411049764"
  s2: "门店日常经营工作流"
  s3: "识别门店经营异常"
  experts: ["AGT-025", "AGT-021"]
  source: xpert-answer-pack
---
# 识别门店经营异常

> 二级工作流「门店日常经营工作流」· 三级任务「识别门店经营异常」· tid `7709037528411049764` · 隶属专家 AGT-025, AGT-021 · 状态 ready

## 技能说明

门店日常经营工作流是「门店运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖门店商品可售率监控、销售目标达成、运营任务调整、经营异常识别与整改的全周期经营管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **指标核算口径与比率推导正确** — 交付物指标核算表覆盖12店×8周=96行，正确推导客单价=销售额/订单数、转化率=订单数/进店客流、可售率=可售SKU/应有SKU、人效=销售额/在岗工时4个比率指标，并计算销售/客流/客单/转化/人效周环比
2. **周/月环比核算口径正确** — 经营月口径正确：基线期P1~P4为上月经营月、当期C1~C4为本月；调整后月环比=当期剔除C4法定假日节点周后C1~C3周均 vs 基线期周均（参与分级）；含节点月环比=C1~C4仅作参考；比率指标月度按期间汇总分子分母后计算
3. **触发规则F1~F6判定完整且假日豁免正确** — 逐店逐周判定F1销售WoW≤-15%、F2客流WoW≤-20%、F3可售率<90%、F4人效WoW≤-15%、F5客单|WoW|≥20%、F6转化WoW≤-15%；C4法定假日周F1/F2/F6不触发、F3/F4/F5仍判定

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

- 本地安装：`cp -r xpert-skills/7709037528411049764 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037528411049764/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
