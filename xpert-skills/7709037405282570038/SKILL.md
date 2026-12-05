---
name: xpert-7709037405282570038
description: "本地补贴与活动工作流是「促销与活动运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖各市场平台补贴计划的规则设计、对象筛选、预算分配、审批执行与效果评估的全生命周期管理。 触发：设计本地补贴规则、本地补贴与活动工作流、补贴策略专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037405282570038"
  s2: "本地补贴与活动工作流"
  s3: "设计本地补贴规则"
  experts: ["AGT-026", "AGT-035"]
  source: xpert-answer-pack
---
# 设计本地补贴规则

> 二级工作流「本地补贴与活动工作流」· 三级任务「设计本地补贴规则」· tid `7709037405282570038` · 隶属专家 AGT-026, AGT-035 · 状态 ready

## 技能说明

本地补贴与活动工作流是「促销与活动运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖各市场平台补贴计划的规则设计、对象筛选、预算分配、审批执行与效果评估的全生命周期管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **补贴规则体系完整性(LB-01~12)** — 完整输出LB-01至LB-12规则编号、判定口径/核心公式与执行动作，覆盖双币与分担口径、补贴形式防叠加、双层毛利准入、三重单件上限、亏本与价保底线、生命周期/库龄/退款/认证、全局与分仓库存、上期ROI与新品、三层分级、多轮迭代预算、L1…
2. **双层毛利准入与三重单件上限口径** — 全局基准贡献毛利率=(售价×85%-成本-基础履约)/售价>=36.0%；欧洲DE(19%VAT)/UK(20%VAT)税后净毛利率>=28.0%；基础单件上限=min(基准贡献毛利-售价×18%, 重量>=3kg大件售价×8%)，北美线上…
3. **30个SKU准入判定与A/B/C三层分级** — 30个SKU全量判定准确：A级主推11个(NB-DB01/NB-Pull/FW-80/BF-150/BF-250/SC-250/MP-60/BS-300/CM-50/TK-100/OC-200，执行80%)；B级常规9个(CS-200/MB…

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

- 本地安装：`cp -r xpert-skills/7709037405282570038 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037405282570038/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
