---
name: xpert-7709037500569112363
description: "经营目标与绩效复盘工作流是「经营管理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖经营目标分解、进度监控、差距预警、复盘归因与改进跟踪的全周期管理。 触发：监控经营目标进度、经营目标与绩效复盘工作流、经营分析专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037500569112363"
  s2: "经营目标与绩效复盘工作流"
  s3: "监控经营目标进度"
  experts: ["AGT-001", "AGT-003"]
  source: xpert-answer-pack
---
# 监控经营目标进度

> 二级工作流「经营目标与绩效复盘工作流」· 三级任务「监控经营目标进度」· tid `7709037500569112363` · 隶属专家 AGT-001, AGT-003 · 状态 ready

## 技能说明

经营目标与绩效复盘工作流是「经营管理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖经营目标分解、进度监控、差距预警、复盘归因与改进跟踪的全周期管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **战役累计进度口径正确** — 净GMV按销售日权重里程碑69.819820%、新客按阶段里程碑78.571429%、复购订单按后移12天的销售权重里程碑31.531532%；不得使用自然日22/39=56.410256%
2. **时间进度类KPI计算与分级正确** — 净GMV实际6,550,000.00、应达6,981,981.98、进度93.812903%→预警；新客6000、应达5,500.00、进度109.090909%→正常；复购订单2050、应达2,900.90、进度70.667702%→严重…
3. **比率类指标方向与阈值正确** — 复购率=1680/22400=7.500000%，目标≥10%，<8%→红色；营销费率=1,088,000/6,550,000=16.610687%，目标≤12%，>14%→红色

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

- 本地安装：`cp -r xpert-skills/7709037500569112363 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037500569112363/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
