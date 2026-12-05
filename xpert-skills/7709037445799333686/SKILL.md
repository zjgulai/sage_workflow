---
name: xpert-7709037445799333686
description: " 触发：配置转化实验方案、转化率优化工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037445799333686"
  s2: "转化率优化工作流"
  s3: "配置转化实验方案"
  experts: ["AGT-023", "AGT-035"]
  source: xpert-answer-pack
---
# 配置转化实验方案

> 二级工作流「转化率优化工作流」· 三级任务「配置转化实验方案」· tid `7709037445799333686` · 隶属专家 AGT-023, AGT-035 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **流量层cap与互斥规则配置正确** — 4个正交流量层：L1页面结构层cap 3,500、L2权益激励层cap 2,500、L3结算链路层cap 2,000、L4内容信任层cap 1,000；cap合计9,000桶=90.0%、名义cap UV 432,000/日且≤10,000…
2. **层内桶位分配与占用校验正确** — 每层自0起点连续无重叠：L1已用2,950桶占cap 84.3%余550（EXP-P01 0~1399+EXP-P02 1400~2449+HOLDOUT-L1 2450~2949）；L2已用2,250占90.0%余250（EXP-I01 …
3. **分流比例守恒与UV勾稽正确** — 7实验每组比例合计=100%、组宽=实验桶位×比例为整数且合计=实验桶位：EXP-P01 1,400=700+420+280（UV 67,200=33,600+20,160+13,440）；EXP-P02 1,050=525+525（50,…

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

- 本地安装：`cp -r xpert-skills/7709037445799333686 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037445799333686/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
