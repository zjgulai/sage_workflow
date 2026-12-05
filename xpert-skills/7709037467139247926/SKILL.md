---
name: xpert-7709037467139247926
description: "平台招商工作流是「平台生态」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖招商需求分析、商家筛选、准入审批、签约管理与供给质量治理的全周期运营。 触发：分析平台招商供给缺口、平台招商工作流、招商运营专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037467139247926"
  s2: "平台招商工作流"
  s3: "分析平台招商供给缺口"
  experts: ["AGT-024", "AGT-025"]
  source: xpert-answer-pack
---
# 分析平台招商供给缺口

> 二级工作流「平台招商工作流」· 三级任务「分析平台招商供给缺口」· tid `7709037467139247926` · 隶属专家 AGT-024, AGT-025 · 状态 ready

## 技能说明

平台招商工作流是「平台生态」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖招商需求分析、商家筛选、准入审批、签约管理与供给质量治理的全周期运营。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **类目供给聚合与映射完整准确** — 24个类目×价格带单元均须建立；54条映射流水中48条有效计入、6条剔除；有效供给总量4,181,500件且与单元汇总闭合
2. **供需缺口量化计算正确** — 24单元均计算供需比、缺口件数、缺口率、过剩件数、过剩率；需求4,570,000件、净缺口388,500件、正向缺口549,500件、结构性过剩161,000件
3. **缺口分级规则与压线判例正确** — P0/P1/P2/P3/平衡/结构性过剩为2/5/4/4/2/7个，合计24；30%、20%、10%压线均按阈值下沿含进入更高优先级档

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

- 本地安装：`cp -r xpert-skills/7709037467139247926 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037467139247926/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
