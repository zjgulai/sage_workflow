---
name: xpert-7709037509498081060
description: "采购谈判与合同工作流是「采购与供应链」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「采购需求确认与供应商报价收集」启动，编排商务条款比较、谈判、合同拟定、审批提交与履约跟踪等原子Skill，交付「可审计的商务条款比较结论与采购合同」。 触发：比较供应商商务条款、采购谈判与合同工作流、采购专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037509498081060"
  s2: "采购谈判与合同工作流"
  s3: "比较供应商商务条款"
  experts: ["AGT-015", "AGT-043"]
  source: xpert-answer-pack
---
# 比较供应商商务条款

> 二级工作流「采购谈判与合同工作流」· 三级任务「比较供应商商务条款」· tid `7709037509498081060` · 隶属专家 AGT-015, AGT-043 · 状态 ready

## 技能说明

采购谈判与合同工作流是「采购与供应链」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「采购需求确认与供应商报价收集」启动，编排商务条款比较、谈判、合同拟定、审批提交与履约跟踪等原子Skill，交付「可审计的商务条款比较结论与采购合同」。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **双标段采购需求基准与多币种汇率口径锁定正确** — 明确LOT-1(SW-01 120,000件/0.008 m³/MOQ上限60,000)、LOT-2(SC-250 180,000个/0.002 m³/MOQ上限90,000)、旺季占比55%、基准日2026-01-12、目标仓LA-DC；…
2. **多贸易术语(EXW/FOB/CIF/含税到仓)DDP LA-DC换算正确** — 按R-02准确加计EXW出口段、EXW/FOB海运与0.8%保险、非含税到仓的美国进口关税及$35/CBM清关派送，算得6家DDP单价(USD)：SUP-02 $9.0408、SUP-01 $9.9265、SUP-03 $10.2200、S…
3. **原始单价≠DDP/TCO排序口径反转归因正确** — 明确指出两标段均发生头名易主：LOT-1中SUP-01原始折USD($6.6000)低于SUP-02($6.8500)，但受28.5%关税($1.9323)与EXW物流推高至$9.9265被SUP-02($9.0408)反超；LOT-2中S…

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

- 本地安装：`cp -r xpert-skills/7709037509498081060 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037509498081060/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
