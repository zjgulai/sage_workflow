---
name: xpert-7709037425338814244
description: "平台招商工作流是「平台招商与商家增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖招商线索评估、入驻申请受理、资质审核、保证金核定、审批分级到开户付款提交的全链路质量门禁。 触发：提交商家入驻审批、平台招商工作流、招商专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037425338814244"
  s2: "平台招商工作流"
  s3: "提交商家入驻审批"
  experts: ["AGT-024", "AGT-025"]
  source: xpert-answer-pack
---
# 提交商家入驻审批

> 二级工作流「平台招商工作流」· 三级任务「提交商家入驻审批」· tid `7709037425338814244` · 隶属专家 AGT-024, AGT-025 · 状态 ready

## 技能说明

平台招商工作流是「平台招商与商家增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖招商线索评估、入驻申请受理、资质审核、保证金核定、审批分级到开户付款提交的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **入驻资质逐项审核完整且缺陷分级正确** — 20份申请均须完成Q1~Q6判定，共120项；通过106项、未通过14项；阻断缺陷6项、可补正缺陷8项；不得用总分替代逐项审核
2. **保证金标准档位核定正确** — 母婴食品50000.00元、喂养/洗护30000.00元、服饰/玩具/家居20000.00元；混合类目取最高档；应缴合计600000.00元
3. **保证金预缴与待缴勾稽正确** — 已预缴390000.00元、待缴210000.00元；应缴-预缴-待缴=0.00；缴纳状态为已足额11份、部分缴纳6份、未缴纳3份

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

- 本地安装：`cp -r xpert-skills/7709037425338814244 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037425338814244/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
