---
name: xpert-7709037470616604457
description: "拉新与激活工作流是「客户增长与会员运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖新客定义、获客成本测算、人群触达与激活转化的全链路质量门禁。 触发：定义目标新客人群、拉新与激活工作流、用户增长经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037470616604457"
  s2: "拉新与激活工作流"
  s3: "定义目标新客人群"
  experts: ["AGT-035", "AGT-032"]
  source: xpert-answer-pack
---
# 定义目标新客人群

> 二级工作流「拉新与激活工作流」· 三级任务「定义目标新客人群」· tid `7709037470616604457` · 隶属专家 AGT-035, AGT-032 · 状态 ready

## 技能说明

拉新与激活工作流是「客户增长与会员运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖新客定义、获客成本测算、人群触达与激活转化的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **五维评分与画像字段完整** — 对G1~G9逐一计算规模分/转化分/成本分/复购周期分与综合得分，公式=0.30适配+0.20规模+0.25转化+0.15成本+0.10复购周期；G10按SG-08不参与评分不计算得分；人群画像具备国家/语言/月龄段/购买力/渠道来源/行为…
2. **T1主攻识别正确** — T1=G1/G5/G2/G4四个，判定条件=得分≥78且转化≥3.5%且成本≤$10且规模≥10,000
3. **T2培育识别正确** — T2=G3/G6/G8三个（得分≥65且规模≥6,000且非T1）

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

- 本地安装：`cp -r xpert-skills/7709037470616604457 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037470616604457/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
