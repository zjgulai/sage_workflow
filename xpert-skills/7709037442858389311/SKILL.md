---
name: xpert-7709037442858389311
description: " 触发：确定供应商候选名单、供应商寻源工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037442858389311"
  s2: "供应商寻源工作流"
  s3: "确定供应商候选名单"
  experts: ["AGT-014", "AGT-007"]
  source: xpert-answer-pack
---
# 确定供应商候选名单

> 二级工作流「供应商寻源工作流」· 三级任务「确定供应商候选名单」· tid `7709037442858389311` · 隶属专家 AGT-014, AGT-007 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **口径与范围正确** — 以附件04 Q1~Q6/S1~S4为唯一判定依据；物料=NB-DB01系列纸尿裤抽取式运输箱内层PE复合印刷内袋、年用量60,000只、峰值月需求10,000只、首批24,000只、基准日2025-11-01、增值税13%/资金年化6.0%…
2. **资格预审判定正确** — 按Q1~Q6对5家逐项判定：SUP-04华塑包装制品厂Q1未过（经营范围无塑料包装制品制造+无食品接触合规证明）淘汰；SUP-01/02/03/05全过进入评分；SUP-03报价有效期2026-01-31恰=Q3下限判通过
3. **统一口径换算正确** — 按附件04公式完成裸价→含税单价（×1.13）→+单位运费（0.032kg×线路运价）→含税到岸价→占用净天数D（预付×交期−尾款×账期）→资金成本（到岸×6.0%×D/365）→TCO-ANN（+一次性费用÷60,000）全链换算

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

- 本地安装：`cp -r xpert-skills/7709037442858389311 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037442858389311/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
