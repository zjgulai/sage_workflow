---
name: xpert-7709037483141795627
description: "组织与零售人力规划工作流是「人力资源」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖组织编制、能力评估、需求预测、人力供给与成本测算的全周期管理。 触发：规划门店人力供给、组织与零售人力规划工作流、门店运营经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037483141795627"
  s2: "组织与零售人力规划工作流"
  s3: "规划门店人力供给"
  experts: ["AGT-004"]
  source: xpert-answer-pack
---
# 规划门店人力供给

> 二级工作流「组织与零售人力规划工作流」· 三级任务「规划门店人力供给」· tid `7709037483141795627` · 隶属专家 AGT-004 · 状态 ready

## 技能说明

组织与零售人力规划工作流是「人力资源」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖组织编制、能力评估、需求预测、人力供给与成本测算的全周期管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **R-01一线需求班次测算正确** — 42个门店-日均按早/晚底线、早/晚4h承载、全天8h承载联合测算；SH-S01/CD-S01设中班（15店-日触发22班），SZ-P01中班=0并将冗余并入晚班；一线总需求221班（早81/中22/晚118）
2. **R-02收银与支持岗差异化口径正确** — 收银基础2班+客流/交易达标+1班（合计113班）；支持岗SH-S01/CD-S01平日1班、周末或O2O达标+1班，SZ-P01固定1班/日×14天=14班（支持合计56班）；全周期三池总需求390班
3. **R-03全职/兼职逐日供给折算正确** — 逐日读取附件02可用工时矩阵并按工时/8.0折算（8h=1.00、6h=0.75、4h=0.50）；准确扣除CD-S01返乡/事假3人、SH-S01离职/培训/病休3人、SZ-P01待到岗1人0h记录；合计有效供给346.50班（2,772…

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

- 本地安装：`cp -r xpert-skills/7709037483141795627 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037483141795627/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
