---
name: xpert-7709037520256077604
description: "退换货与退款工作流是「售后服务」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖退换货受理、审核、退货物流、质检、退款执行与状态流转的全链路售后管理。 触发：更新售后处理状态、退换货与退款工作流、售后客服专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037520256077604"
  s2: "退换货与退款工作流"
  s3: "更新售后处理状态"
  experts: ["AGT-037", "AGT-020"]
  source: xpert-answer-pack
---
# 更新售后处理状态

> 二级工作流「退换货与退款工作流」· 三级任务「更新售后处理状态」· tid `7709037520256077604` · 隶属专家 AGT-037, AGT-020 · 状态 ready

## 技能说明

退换货与退款工作流是「售后服务」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖退换货受理、审核、退货物流、质检、退款执行与状态流转的全链路售后管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **售后状态机模型与口径建立完整正确** — 四类售后单路径、合法流转（路径顺推/审核拒绝/质检不合格拒绝/超时关闭/新建受理）、终态定义完整；123张售后单按类型×当前状态积压矩阵闭合
2. **状态流转积压核算正确** — 售后类型×当前状态积压矩阵全部正确，合计123张；在途85张、终态38张（已完成24/已拒绝9/已关闭5）
3. **SLA时效核算与超时分级正确** — 85张在途单停留时长、SLA小时、超时倍数、分级全部正确：正常29、一级超时25、二级超时31；停留=基准时点-状态进入时间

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

- 本地安装：`cp -r xpert-skills/7709037520256077604 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037520256077604/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
