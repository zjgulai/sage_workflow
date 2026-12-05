---
name: xpert-7709037476783066916
description: "效果广告投放工作流是「广告投放」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从\"大促档期广告投放目标定义\"启动，编排原子Skill并交付\"形成可复算、可审批、可下发的广告投放目标定义表\"。 触发：定义广告投放目标、效果广告投放工作流、广告投放经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037476783066916"
  s2: "效果广告投放工作流"
  s3: "定义广告投放目标"
  experts: ["AGT-032"]
  source: xpert-answer-pack
---
# 定义广告投放目标

> 二级工作流「效果广告投放工作流」· 三级任务「定义广告投放目标」· tid `7709037476783066916` · 隶属专家 AGT-032 · 状态 ready

## 技能说明

效果广告投放工作流是「广告投放」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从"大促档期广告投放目标定义"启动，编排原子Skill并交付"形成可复算、可审批、可下发的广告投放目标定义表"。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **新品无历史数据边界与三口径锚定完整** — 明确AS-01无本品历史投放/成交数据；不得虚构历史ROAS/CPA/CVR；同时使用类目基准、竞品首发对标、利润率倒推三口径，并说明类目/竞品等权50%/50%
2. **利润率倒推CPA上限计算正确** — 首单贡献率=58%-5%-8%=45%；首单贡献=109×45%=49.05元；90天LTV贡献=49.05×(1+52%×1.55)=88.5843元；稳定期CPA上限=88.5843×70%=62.01元
3. **类目与竞品锚定复算正确** — 抖音/天猫/京东基准锚定CPA分别为59.28/62.41/57.52元；稳定锚定CPA为59.28/62.01/57.52元，天猫被利润率上限约束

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

- 本地安装：`cp -r xpert-skills/7709037476783066916 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037476783066916/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
