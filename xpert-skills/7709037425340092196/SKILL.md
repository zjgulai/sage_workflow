---
name: xpert-7709037425340092196
description: "效果广告投放工作流是「广告投放」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从\"大促档期广告投放目标定义\"启动，编排原子Skill并交付\"形成可复算、可审批、可下发的广告投放目标定义表\"。 触发：定义广告投放目标、效果广告投放工作流、广告投放经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037425340092196"
  s2: "效果广告投放工作流"
  s3: "定义广告投放目标"
  experts: ["AGT-032"]
  source: xpert-answer-pack
---
# 定义广告投放目标

> 二级工作流「效果广告投放工作流」· 三级任务「定义广告投放目标」· tid `7709037425340092196` · 隶属专家 AGT-032 · 状态 ready

## 技能说明

效果广告投放工作流是「广告投放」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从"大促档期广告投放目标定义"启动，编排原子Skill并交付"形成可复算、可审批、可下发的广告投放目标定义表"。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **R-02 GMV/ROAS反推正确** — 由预算总盘2,580,000元×混合ROAS下限4.20反推GMV底线10,836,000元；自下而上目标GMV11,046,638元、混合ROAS4.2816、底线余量210,638元
2. **R-03平台预算分配正确** — 按历史归因GMV×CNY机会系数分配：天猫/淘宝807,403元(31.29%)、京东608,404元(23.58%)、抖音电商748,450元(29.01%)、拼多多415,743元(16.11%)，合计恰为2,580,000元且四平台占…
3. **R-04阶段预算拆分正确** — 每平台按预热25%/爆发55%/返场20%拆分并最大余数法取整：天猫/淘宝201,851/444,072/161,480，京东152,101/334,622/121,681，抖音电商187,112/411,648/149,690，拼多多10…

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

- 本地安装：`cp -r xpert-skills/7709037425340092196 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037425340092196/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
