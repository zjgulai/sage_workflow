---
name: xpert-7709037530175590163
description: "履约网络规划工作流是「供应链与履约」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖区域履约需求预测、安全库存、分仓补货与运输约束的全链路决策。 触发：预测区域履约需求、履约网络规划工作流、供应链计划专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037530175590163"
  s2: "履约网络规划工作流"
  s3: "预测区域履约需求"
  experts: ["AGT-020", "AGT-016"]
  source: xpert-answer-pack
---
# 预测区域履约需求

> 二级工作流「履约网络规划工作流」· 三级任务「预测区域履约需求」· tid `7709037530175590163` · 隶属专家 AGT-020, AGT-016 · 状态 ready

## 技能说明

履约网络规划工作流是「供应链与履约」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖区域履约需求预测、安全库存、分仓补货与运输约束的全链路决策。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **区域需求预测基线构建正确** — 必须使用2026-10/11/12常规需求，先按天数和当月季节系数去季节化，再按0.20/0.30/0.50加权；不得直接平均原始月销量
2. **常规季节系数与低置信收缩正确** — 置信度≥0.70直接使用原始系数；R06置信度0.58低于阈值，12行预测必须按1+置信度×(原始系数-1)收缩；大促系数固定1.000000
3. **新区域冷启动处理正确** — R07历史行数必须为0；基线按R05权重0.60、R04权重0.40类比并乘0.72；波动率放大1.25倍；12行预测标记冷启动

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

- 本地安装：`cp -r xpert-skills/7709037530175590163 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037530175590163/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
