---
name: xpert-7709037551482539818
description: "店铺经营计划工作流是「店铺运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖销售目标拆解、货品结构规划、活动日历制定与目标差异复盘的全周期经营计划管理。 触发：制定店铺活动日历、店铺经营计划工作流、大促运营经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037551482539818"
  s2: "店铺经营计划工作流"
  s3: "制定店铺活动日历"
  experts: ["AGT-021", "AGT-001"]
  source: xpert-answer-pack
---
# 制定店铺活动日历

> 二级工作流「店铺经营计划工作流」· 三级任务「制定店铺活动日历」· tid `7709037551482539818` · 隶属专家 AGT-021, AGT-001 · 状态 ready

## 技能说明

店铺经营计划工作流是「店铺运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖销售目标拆解、货品结构规划、活动日历制定与目标差异复盘的全周期经营计划管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **目标拆解依据与计算正确** — 明确新店无本店同比基数，使用3家同业态新店曲线均值8%/10%/32%/50%作为替代；乘季节/大促节点指数0.92/0.88/1.04/1.08后归一化，目标GMV拆为227,687.55/272,235.11/1,029,543.70/…
2. **GMV分解链逐环勾稽** — 按GMV=UV×转化率×客单价计算：全期基线GMV 2,408,125.60元，计划GMV 3,361,348.76元，增量953,223.16元；UV 664,197.62、订单16,007.29、CR 2.41%、AOV 209.99元
3. **折扣合规判定正确** — C18折扣32%且05-15早于D61，因超过清仓30%硬上限和清仓时点限制被淘汰；C13~C15的25%平台协同档限于618窗口，C16清仓30%且在D61后合规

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

- 本地安装：`cp -r xpert-skills/7709037551482539818 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037551482539818/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
