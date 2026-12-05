---
name: xpert-7709037487876312895
description: " 触发：更新退货库存状态、退货逆向履约工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037487876312895"
  s2: "退货逆向履约工作流"
  s3: "更新退货库存状态"
  experts: ["AGT-020"]
  source: xpert-answer-pack
---
# 更新退货库存状态

> 二级工作流「退货逆向履约工作流」· 三级任务「更新退货库存状态」· tid `7709037487876312895` · 隶属专家 AGT-020 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **单据索引与流水完整性** — 正确识别换货单64张、补发单32张、退货入库流水59条、出库流水71条、占用变动流水171条，逐单建立单据号/原订单号/渠道/SKU/数量/日期/记录状态索引与流水号索引，无遗漏、无重复、无串项。
2. **换货单差异判定与挂起触发** — 正确计算每张换货单实收数量与RMA预期差异，判定一致44张、短少容差内9张、短少超差3张、多收3张、不适用5张；短少超差与多收单挂起核实不出库。
3. **质检分级与入库去向归集** — 正确按质检分级归集59条入库流水：可售回架33条、残品10条、报废10条、返修4条、无实物2条；可售回架回补可售库存，其余入对应结存桶。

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

- 本地安装：`cp -r xpert-skills/7709037487876312895 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037487876312895/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
