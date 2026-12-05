---
name: xpert-7709037467470663460
description: " 触发：配置广告投放计划、效果广告投放工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037467470663460"
  s2: "效果广告投放工作流"
  s3: "配置广告投放计划"
  experts: ["AGT-032"]
  source: xpert-answer-pack
---
# 配置广告投放计划

> 二级工作流「效果广告投放工作流」· 三级任务「配置广告投放计划」· tid `7709037467470663460` · 隶属专家 AGT-032 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **三级计划层级完整** — 正确识别并保留campaign/adgroup/ad三级层级：4个campaign、12个AdGroup、24个Ad、12个定向组合；每个AdGroup归属唯一campaign，每个Ad归属唯一AdGroup
2. **预算缺口识别准确** — 识别3个预算不足判例：CAMP-618-01申请238,000>预算220,000缺口18,000；CAMP-618-03申请145,000>预算130,000缺口15,000；AG-403申请16,000<最低学习预算17,000
3. **预算归一与最低学习预算复算正确** — 按申请占比归一并补足最低学习预算，最终预算为AG-101 87,815.13、AG-102 75,798.32、AG-103 56,386.55、AG-201 55,000.00、AG-202 36,000.00、AG-203 29,000…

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

- 本地安装：`cp -r xpert-skills/7709037467470663460 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037467470663460/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
