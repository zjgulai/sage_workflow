---
name: xpert-7709037436701642550
description: "客户投诉处理工作流是「客户体验与售后服务」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖投诉受理、事实核验、方案制定、赔付审批与根因改进的全链路质量门禁。 触发：制定投诉解决方案、客户投诉处理工作流、客服专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037436701642550"
  s2: "客户投诉处理工作流"
  s3: "制定投诉解决方案"
  experts: ["AGT-037"]
  source: xpert-answer-pack
---
# 制定投诉解决方案

> 二级工作流「客户投诉处理工作流」· 三级任务「制定投诉解决方案」· tid `7709037436701642550` · 隶属专家 AGT-037 · 状态 ready

## 技能说明

客户投诉处理工作流是「客户体验与售后服务」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖投诉受理、事实核验、方案制定、赔付审批与根因改进的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **R-03方案矩阵判定完整正确** — 35张工单全部定方案；待核实3→先核实后处理、不属实4→证据说明拒绝（P0 CP-2009升级人工挽留）；属实/部分属实按类型×严重度×诉求分流
2. **R-04金额公式与币种口径正确** — 全额退款=订单CNY、部分退款=订单CNY×比例、补发成本=Σ涉事件SKU成本×数量；合计退款¥4,776.53/补偿¥216.23/补发¥719.00
3. **无理由退货窗口与缺货转退款正确** — 窗口内属实/部分属实+诉求含退货+类型∈{破损/错漏/质量/描述}→退货退款4张（CP-2006拼多多15天/CP-2019抖音7天/CP-2030官网7天/CP-2034门店7天）；涉事件SKU缺货→转全额退款（CP-2002 BB-11…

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

- 本地安装：`cp -r xpert-skills/7709037436701642550 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037436701642550/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
