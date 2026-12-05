---
name: xpert-7709037446717706020
description: "采购谈判与合同工作流是「采购与供应链」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「采购需求确认与供应商报价收集」启动，编排商务条款比较、谈判、合同拟定、审批提交与履约跟踪等原子Skill，交付「可审计的商务条款比较结论与采购合同」。 触发：分析采购成本结构、采购谈判与合同工作流、采购专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037446717706020"
  s2: "采购谈判与合同工作流"
  s3: "分析采购成本结构"
  experts: ["AGT-015", "AGT-043"]
  source: xpert-answer-pack
---
# 分析采购成本结构

> 二级工作流「采购谈判与合同工作流」· 三级任务「分析采购成本结构」· tid `7709037446717706020` · 隶属专家 AGT-015, AGT-043 · 状态 ready

## 技能说明

采购谈判与合同工作流是「采购与供应链」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「采购需求确认与供应商报价收集」启动，编排商务条款比较、谈判、合同拟定、审批提交与履约跟踪等原子Skill，交付「可审计的商务条款比较结论与采购合同」。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **税制口径统一与R-02报价分解核验全部正确** — 采用未税净成本CNY为主口径并同步换算13%含税价；精准检出并修正5项核验异常，得6家核验未税报价与净调整：SUP-01 ¥504.20（-12.50：算术-6.50与买断模-6.00）、SUP-02 ¥459.00（-9.88：BB-M0…
2. **R-03标准成本差异拆解（MPV/MUV与恒等校验）准确** — 严格按直接材料（MPV价差+MUV量差）+加工+模具+物流+管理+利润拆解总差异且差额校验=0.00：SUP-04 +¥80.50/+13.42%（材料+28.50[MPV+25/MUV+3.5]、管利合计+54.00）、SUP-01 +¥…
3. **R-04成本占比基准比对与36项超限预警精准** — 以核验未税报价为分母计算6大成本桶占比并对照附件03阈值：精准检出8项超上限与1项低于下限——SUP-04管理9.70%(>6.5%)与利润11.46%(>8.5%)挤压材料至64.14%(<64.5%)、SUP-01管理8.13%与利润9…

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

- 本地安装：`cp -r xpert-skills/7709037446717706020 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037446717706020/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
