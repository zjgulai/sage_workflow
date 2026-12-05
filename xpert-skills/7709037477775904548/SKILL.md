---
name: xpert-7709037477775904548
description: " 触发：检查门店活动准备、门店促销执行工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037477775904548"
  s2: "门店促销执行工作流"
  s3: "检查门店活动准备"
  experts: ["AGT-026", "AGT-025"]
  source: xpert-answer-pack
---
# 检查门店活动准备

> 二级工作流「门店促销执行工作流」· 三级任务「检查门店活动准备」· tid `7709037477775904548` · 隶属专家 AGT-026, AGT-025 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **验收口径与清单结构理解正确** — 正确识别验收结构=四域25项/店（物料到位8/人员排班6/价签更换6/收银规则配置5）、关键项7项（M01/M02/H01/H02/P01/C01/C02）、单项三档得分达标1.0/部分达标0.5/未达标0、总达标率分母=25、检查基准日2…
2. **物料到位域判定正确** — 逐项套用附件01标准与附件03计量：MD-105赠品到店883/950=92.9%部分达标、MD-103宣传品498/600=83.0%未达标、MD-106宣传品492/600=82.0%未达标且试用装792/1100=72.0%未达标、M…
3. **人员排班域判定正确** — 正确判定：六店H01排班覆盖率均≥100%达标；MD-102管理持证3/4=75.0%部分达标（关键项H02）；MD-104促销专员覆盖5/6=83.3%部分、高峰双收银5/6=83.3%部分、支援到岗3/5=60.0%未达标、培训17/2…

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

- 本地安装：`cp -r xpert-skills/7709037477775904548 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037477775904548/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
