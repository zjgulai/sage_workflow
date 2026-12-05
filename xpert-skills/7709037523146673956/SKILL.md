---
name: xpert-7709037523146673956
description: " 触发：制定商品抽检方案、商品质量标准工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037523146673956"
  s2: "商品质量标准工作流"
  s3: "制定商品抽检方案"
  experts: ["AGT-018"]
  source: xpert-answer-pack
---
# 制定商品抽检方案

> 二级工作流「商品质量标准工作流」· 三级任务「制定商品抽检方案」· tid `7709037523146673956` · 隶属专家 AGT-018 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **抽样标准与方式正确** — 明确采用GB/T 2828.1-2012（等同ISO 2859-1:1999）计数抽样，一次抽样、正常检验；说明检验批=品类×渠道层级季度在售量合计，样品从层级内各在售批次按批次量比例随机抽取；正确理解AQL为接收质量限而非批内允许不合格率…
2. **批次分层完整且与台账勾稽** — 将78个在售批次归并为22个品类×渠道检验批，6品类×4渠道（洗护与出行装备仅3渠道无跨境）；逐层级列出批次数与在售批次量，合计268,350件，与附件01层级汇总一致
3. **风险评分计算正确** — 按综合风险分=0.40×品类危害分+0.30×供应商质量风险分+0.30×渠道客诉风险分计算；供应商质量风险分=min(100,批次不合格率%×25)、渠道客诉风险分=min(100,客诉率件/万件×6)；分级阈值≥70高/40~69中/<…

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

- 本地安装：`cp -r xpert-skills/7709037523146673956 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037523146673956/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
