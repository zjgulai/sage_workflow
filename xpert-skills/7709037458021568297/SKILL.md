---
name: xpert-7709037458021568297
description: " 触发：计算门店商品损耗、零售损耗与防损工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037458021568297"
  s2: "零售损耗与防损工作流"
  s3: "计算门店商品损耗"
  experts: ["AGT-017", "AGT-018"]
  source: xpert-answer-pack
---
# 计算门店商品损耗

> 二级工作流「零售损耗与防损工作流」· 三级任务「计算门店商品损耗」· tid `7709037458021568297` · 隶属专家 AGT-017, AGT-018 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **损耗核算范围与明细台账完整性** — 正确识别本核算期2026-01-05至2026-03-05共60天、8家门店、7个品类、5类损耗，损耗明细记录共104条，逐条使用单号、门店、类型、品类、SKU数、数量、单位成本、成本额、赔付率、追回额、净损耗额、日期、证据位置建立索引，无…
2. **损耗类型分类与计价口径执行** — 正确执行5类损耗分类：破损损耗BRK、过期报损EXP、盘亏损耗SHR、瑕疵报损DMG、其他损耗OTH；逐条按成本额=数量×单位成本、追回额=成本额×赔付率、净损耗额=成本额-追回额复算，追回率区间按附件02口径（BRK/DMG有追回、EXP…
3. **门店维度损耗率测算与分级判定** — 按8家门店分别汇总净损耗额与本期销售额，损耗率=净损耗额÷销售额保留6位小数；>1.20%判严重损耗门店、>0.80%且≤1.20%判高损耗门店、≤0.80%判正常；MD-HZ02判严重、MD-SH03判高损耗、其余6店判正常。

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

- 本地安装：`cp -r xpert-skills/7709037458021568297 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037458021568297/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
