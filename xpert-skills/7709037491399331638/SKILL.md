---
name: xpert-7709037491399331638
description: "业务实验与因果评估工作流是「数据与增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖业务假设定义、实验分流配置、指标显著性检验、因果结论判定与实验复盘的全周期因果推断工作，交付可复算、可审计的实验工程与统计结论。 触发：检验实验指标差异、业务实验与因果评估工作流、数据分析师"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037491399331638"
  s2: "业务实验与因果评估工作流"
  s3: "检验实验指标差异"
  experts: ["AGT-035"]
  source: xpert-answer-pack
---
# 检验实验指标差异

> 二级工作流「业务实验与因果评估工作流」· 三级任务「检验实验指标差异」· tid `7709037491399331638` · 隶属专家 AGT-035 · 状态 ready

## 技能说明

业务实验与因果评估工作流是「数据与增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖业务假设定义、实验分流配置、指标显著性检验、因果结论判定与实验复盘的全周期因果推断工作，交付可复算、可审计的实验工程与统计结论。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **SRM样本比率检验完整且可手算验证** — 列明对照/处理会话、期望值、两组卡方贡献、χ²、df=1、p值和判定；p=0.107495不得误为漂移；用sqrt(χ²×N)反推不平衡量
2. **订单转化率双侧两比例z检验正确** — CVR分子分母、两组合并比例、合并SE、z、未舍入p、6位小数p、相对提升和95%CI全部给出；z×SE反推率差为0
3. **连续指标AOV Welch t检验正确** — 从订单级明细计算n、均值、样本SD、Welch SE、t、df、p和95%CI；不得假设等方差；t×SE反推均值差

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

- 本地安装：`cp -r xpert-skills/7709037491399331638 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037491399331638/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
