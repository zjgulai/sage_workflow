---
name: xpert-7709037363448188735
description: "采购谈判与合同工作流是「采购与供应链」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「采购需求确认与供应商报价收集」启动，编排商务条款比较、谈判、合同拟定、审批提交与履约跟踪等原子Skill，交付「可审计的商务条款比较结论与采购合同」。 触发：提交采购合同审批、采购谈判与合同工作流、采购专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037363448188735"
  s2: "采购谈判与合同工作流"
  s3: "提交采购合同审批"
  experts: ["AGT-015", "AGT-043"]
  source: xpert-answer-pack
---
# 提交采购合同审批

> 二级工作流「采购谈判与合同工作流」· 三级任务「提交采购合同审批」· tid `7709037363448188735` · 隶属专家 AGT-015, AGT-043 · 状态 ready

## 技能说明

采购谈判与合同工作流是「采购与供应链」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「采购需求确认与供应商报价收集」启动，编排商务条款比较、谈判、合同拟定、审批提交与履约跟踪等原子Skill，交付「可审计的商务条款比较结论与采购合同」。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **多币种金额复核与CNY折算准确** — 正确汇总24行SKU货款并叠加运费/保险，按CNY=1.00、USD/CNY=7.10、EUR/CNY=7.80逐份折算，12份合同CNY总额=¥12,068,420.00（CNY 7份¥4,808,700.00 / USD 3份$824,…
2. **PR偏差与五大品类Q2预算池滚动校验正确** — 识别CT-2026Q2-10超PR批准额+8.86%（>5%容差）且导致POOL-03喂养电器池发生预算赤字-¥642,800.00；同时明确POOL-03排在其前的CT-2026Q2-04扣减后尚余¥578,400.00充足；核实POOL…
3. **基础审批层级与ESC升级触发路由判定准确** — 按R-02判定Base_Tier（L1 2份/L2 6份/L3 3份/L4 1份），并按R-03准确识别ESC-01（4次：CT-06/09/10/11）、ESC-02（2次：CT-05/10）、ESC-03（1次：CT-10）共5份升级合…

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

- 本地安装：`cp -r xpert-skills/7709037363448188735 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037363448188735/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
