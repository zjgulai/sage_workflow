---
name: xpert-7709037461356154665
description: "资本项目与投资者沟通工作流是「财务/投资者关系」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖资本支出申请与审批路由、资本项目模型构建与回报评估、投资者材料编制与数据核验、对外披露边界检查的全链路质量门禁。 触发：编制投资者沟通材料、资本项目与投资者沟通工作流、投资者关系专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037461356154665"
  s2: "资本项目与投资者沟通工作流"
  s3: "编制投资者沟通材料"
  experts: ["AGT-041", "MGT-001"]
  source: xpert-answer-pack
---
# 编制投资者沟通材料

> 二级工作流「资本项目与投资者沟通工作流」· 三级任务「编制投资者沟通材料」· tid `7709037461356154665` · 隶属专家 AGT-041, MGT-001 · 状态 ready

## 技能说明

资本项目与投资者沟通工作流是「财务/投资者关系」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖资本支出申请与审批路由、资本项目模型构建与回报评估、投资者材料编制与数据核验、对外披露边界检查的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **碳排放总量与Scope结构正确性** — 交付物碳排放总量=Scope1 65.79+Scope2市场法596.79+Scope3 2,488.11=3,150.69 tCO2e，地理位置法口径3,220.41作对照；Scope3占比78.97%；YoY=+12.27%（分母=20…
2. **Scope2双口径与绿电处理** — Scope2按场地×国别因子复算：地理法=Σ用电×因子=666.51、市场法=Σ(用电-绿电)×因子+绿电×0=596.79；绿电120/1,214MWh=9.88%；六场地（杭州总部/杭州仓/上海/成都/德国柏林/墨西哥华雷斯）齐全
3. **Scope3六类核算与上期重述处理** — Scope3六类合计2,488.11 tCO2e：头程海运521.51+空运85.48+末端配送1,569.92(356.8万件×4.40)+通勤24.39+差旅154.75+逆向132.06；2024重述后2,135.96 vs 原披露2…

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

- 本地安装：`cp -r xpert-skills/7709037461356154665 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037461356154665/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
