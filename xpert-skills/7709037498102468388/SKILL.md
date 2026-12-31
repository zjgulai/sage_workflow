---
name: xpert-7709037498102468388
description: " 触发：制定经营纠偏方案、经营目标与绩效复盘工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037498102468388"
  s2: "经营目标与绩效复盘工作流"
  s3: "制定经营纠偏方案"
  experts: ["AGT-001", "AGT-003"]
  source: xpert-answer-pack
---
# 制定经营纠偏方案

> 二级工作流「经营目标与绩效复盘工作流」· 三级任务「制定经营纠偏方案」· tid `7709037498102468388` · 隶属专家 AGT-001, AGT-003 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **退货回冲净销售口径正确** — 双11毛销售10,550,000.00元、已入账退货422,000.00元、预计最终退货680,150.00元、补提回冲258,150.00元；调整后双11净销售9,869,850.00元
2. **贡献毛利回冲与经营位置复算正确** — 调整后双11贡献毛利3,175,814.25元；累计净销售20,069,850.00元、贡献毛利6,539,114.25元、毛利率32.581779%、新客10,500人
3. **阶段缺口与剩余目标区分正确** — 较11-11阶段计划净销售差3,330,150.00元、新客差2,500人、毛利率差1.418221pct；剩余Q4目标净销售15,930,150.00元、新客9,500人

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

- 本地安装：`cp -r xpert-skills/7709037498102468388 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037498102468388/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
