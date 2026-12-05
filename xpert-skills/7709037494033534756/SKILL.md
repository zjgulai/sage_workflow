---
name: xpert-7709037494033534756
description: "采购谈判与合同工作流是「采购与供应链」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「采购需求确认与供应商报价收集」启动，编排商务条款比较、谈判、合同拟定、审批提交与履约跟踪等原子Skill，交付「可审计的商务条款比较结论与采购合同」。 触发：核验采购合同条款、采购谈判与合同工作流、采购专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037494033534756"
  s2: "采购谈判与合同工作流"
  s3: "核验采购合同条款"
  experts: ["AGT-015", "AGT-043"]
  source: xpert-answer-pack
---
# 核验采购合同条款

> 二级工作流「采购谈判与合同工作流」· 三级任务「核验采购合同条款」· tid `7709037494033534756` · 隶属专家 AGT-015, AGT-043 · 状态 ready

## 技能说明

采购谈判与合同工作流是「采购与供应链」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「采购需求确认与供应商报价收集」启动，编排商务条款比较、谈判、合同拟定、审批提交与履约跟踪等原子Skill，交付「可审计的商务条款比较结论与采购合同」。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **待审合同与120条条款全量解析完整准确** — 完整解析附件01/02全部10份国际采购合同（28,500台/套，总额$1,622,050.00 / ¥11,516,555.00）及120条条款明细（北美6份$1,063,550.00、欧洲4份$558,500.00；FOB 7份$1,0…
2. **对照标准模板V2026-INTL-DUR判定条款偏离正确** — 严格区分FOB/DDP术语及北美/欧洲标准（如北美PLI>=$5M vs 欧洲>=$3M），判定38条偏离（12红线/9重大/17一般）、4条正向优于模板（CTR-03 CL-11、CTR-05 CL-03、CTR-06 CL-07、CTR…
3. **R-03风险评分与R-04财务敞口及PLI缺口精算准确** — 按权重×偏离分算得全批次风险总分349分（极高风险12条/高风险4条/中风险10条/低风险12条）；按附件03敞口系数算得总财务敞口$508,041.50（¥3,607,094.65，占比31.32%）；单列PLI保额总缺口$9,500,0…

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

- 本地安装：`cp -r xpert-skills/7709037494033534756 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037494033534756/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
