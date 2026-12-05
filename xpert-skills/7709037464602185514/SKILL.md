---
name: xpert-7709037464602185514
description: "客户生命周期运营工作流是「客户运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖客户分层、阶段判定、转化监控、预警触达与复购增长的全周期运营管理。 触发：监控客户阶段转化、客户生命周期运营工作流、客户生命周期运营经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037464602185514"
  s2: "客户生命周期运营工作流"
  s3: "监控客户阶段转化"
  experts: ["AGT-034"]
  source: xpert-answer-pack
---
# 监控客户阶段转化

> 二级工作流「客户生命周期运营工作流」· 三级任务「监控客户阶段转化」· tid `7709037464602185514` · 隶属专家 AGT-034 · 状态 ready

## 技能说明

客户生命周期运营工作流是「客户运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖客户分层、阶段判定、转化监控、预警触达与复购增长的全周期运营管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **全量等级重算完整执行** — 对附件02全部1108笔订单剔除2笔已退款后按会员聚合，按MB-001~004对180名会员逐一判定等级，四级分布=普通43/银卡68/金卡52/铂金17
2. **退款/跳级/队列边界值处理正确** — 正确处理四类边界：MB-084近365天表面累计1574含已退款200→有效1374判金卡非铂金；MB-101表面671含退款80→有效591判银卡非金卡；MB-180单笔直升金卡记一次'普通→金卡'事件不计入任何银卡队列；MB-024银卡…
3. **双期快照口径一致与环比正确** — 以2025-12-01为基准用同一套规则（含当日复核结果）核对附件04快照：普通48/银卡63/金卡54/铂金15，并正确计算环比-5/+5/-2/+2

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

- 本地安装：`cp -r xpert-skills/7709037464602185514 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037464602185514/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
