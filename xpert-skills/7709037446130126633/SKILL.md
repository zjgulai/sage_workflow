---
name: xpert-7709037446130126633
description: "履约网络规划工作流是「供应链与履约」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖订单空间分布、集中度、区域分级、履约成本与网络优化建议的全链路分析。 触发：分析订单空间分布、履约网络规划工作流、供应链分析师"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037446130126633"
  s2: "履约网络规划工作流"
  s3: "分析订单空间分布"
  experts: ["AGT-020", "AGT-016"]
  source: xpert-answer-pack
---
# 分析订单空间分布

> 二级工作流「履约网络规划工作流」· 三级任务「分析订单空间分布」· tid `7709037446130126633` · 隶属专家 AGT-020, AGT-016 · 状态 ready

## 技能说明

履约网络规划工作流是「供应链与履约」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖订单空间分布、集中度、区域分级、履约成本与网络优化建议的全链路分析。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **订单空间分布还原完整** — 覆盖21个目的国、12个月、3个区域、海外仓发/跨境直发双模式；总订单、仓发、直发、件数、GMV原币和GMVUSD均可从附件02逐行复算
2. **集中度指标计算正确** — CR1/CR3/CR5和HHI必须使用同一总订单分母，订单量排名正确，百分比保留6位小数
3. **区域分级与长尾判定正确** — A/B/C/D四级同时看年订单量与活跃月数；600/1200单、10/11活跃月边界必须按规则处理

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

- 本地安装：`cp -r xpert-skills/7709037446130126633 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037446130126633/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
