---
name: xpert-7709037461355351849
description: " 触发：识别跨境清关异常、国际履约工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037461355351849"
  s2: "国际履约工作流"
  s3: "识别跨境清关异常"
  experts: ["AGT-019", "AGT-020"]
  source: xpert-answer-pack
---
# 识别跨境清关异常

> 二级工作流「国际履约工作流」· 三级任务「识别跨境清关异常」· tid `7709037461355351849` · 隶属专家 AGT-019, AGT-020 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **清关异常识别范围与台账完整性** — 正确识别本期2025-09-01至2025-10-30共60天、5个销售渠道、9个目的国/地区、6个出口口岸的180票出口报关单，清关异常事件共26条（每票异常报关单对应1条事件），逐条使用异常编号、报关单号、渠道、目的国、异常类型、异常说…
2. **四类异常分类与判定口径执行** — 正确执行4类异常分类：单证异常DOC（缺失/不符单证按项计数）、查验扣留INS（海关查验实际扣留日历日）、税费争议TAX（海关核定补税差异USD）、HS归类错误HS（ROUND(申报金额USD×复核税费率差,2)测算敞口）；DOC/INS类…
3. **异常分级判定与恰压线处理** — 按附件02阈值对26条异常逐条分级：查验扣留>10天或税费争议差异>5000.00USD或HS归类差异>3000.00USD判严重；查验扣留>5天或税费争议差异>1000.00USD或HS归类差异>500.00USD或缺失单证≥3项判重要；…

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

- 本地安装：`cp -r xpert-skills/7709037461355351849 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037461355351849/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
