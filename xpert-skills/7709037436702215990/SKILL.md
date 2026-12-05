---
name: xpert-7709037436702215990
description: "整合营销传播工作流是「品牌营销」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖营销传播目标设定、渠道策略制定、预算分配与约束校验、传播内容一致性核验与效果复盘的全链路管理。 触发：定义营销传播目标、整合营销传播工作流、品牌营销经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037436702215990"
  s2: "整合营销传播工作流"
  s3: "定义营销传播目标"
  experts: ["AGT-029", "AGT-030"]
  source: xpert-answer-pack
---
# 定义营销传播目标

> 二级工作流「整合营销传播工作流」· 三级任务「定义营销传播目标」· tid `7709037436702215990` · 隶属专家 AGT-029, AGT-030 · 状态 ready

## 技能说明

整合营销传播工作流是「品牌营销」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖营销传播目标设定、渠道策略制定、预算分配与约束校验、传播内容一致性核验与效果复盘的全链路管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **GMV自下而上拆解完整且闭合** — 必须覆盖6渠道×4季度共24条记录；渠道合计、季度合计和年度合计一致；提报GMV合计114860427.40元，最终GMV目标112193177.40元
2. **漏斗KPI反推公式正确** — 必须按订单=会话×CVR、GMV=订单×AOV反推；目标订单706050、目标会话17730000、综合CVR3.982234%、综合AOV158.90元
3. **漏斗不自洽判例识别与校正正确** — 必须定位CH03/Q4：提报7100000.00元，反推6804000.00元，校正296000.00元；其余23行自洽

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

- 本地安装：`cp -r xpert-skills/7709037436702215990 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037436702215990/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
