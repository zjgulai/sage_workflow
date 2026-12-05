---
name: xpert-7709037448730808107
description: " 触发：提交商家清退审批、商家清退工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037448730808107"
  s2: "商家清退工作流"
  s3: "提交商家清退审批"
  experts: ["AGT-024", "AGT-027"]
  source: xpert-answer-pack
---
# 提交商家清退审批

> 二级工作流「商家清退工作流」· 三级任务「提交商家清退审批」· tid `7709037448730808107` · 隶属专家 AGT-024, AGT-027 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **批次范围与商家索引完整性** — 正确识别强制清退批次共36个商家，逐商家保留商家ID、主体、违规类型、90天GMV、投诉量、未结订单、重复违规、风险总分、审批等级、待退金额和保证金余额；无遗漏、无重复、无串项。
2. **风险评分与分级审批链编排正确** — 按违规基础分、GMV、投诉、未结订单、重复违规复算风险总分；A重大8个、B加强14个、C标准14个；85/60/59三个边界判例正确。
3. **证据包逐项组装与完整性判断正确** — 按10项证据逐商家判定有效证据数、关键缺失数和完整率；完整18个、条件完整12个、不闭合6个；A/B/C门槛10/9/8正确。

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

- 本地安装：`cp -r xpert-skills/7709037448730808107 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037448730808107/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
