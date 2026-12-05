---
name: xpert-7709037538740588329
description: "经营目标与绩效复盘工作流是「经营管理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖经营目标分解、进度监控、差距预警、复盘归因与改进跟踪的全周期管理。 触发：监控经营目标进度、经营目标与绩效复盘工作流、经营分析专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037538740588329"
  s2: "经营目标与绩效复盘工作流"
  s3: "监控经营目标进度"
  experts: ["AGT-001", "AGT-003"]
  source: xpert-answer-pack
---
# 监控经营目标进度

> 二级工作流「经营目标与绩效复盘工作流」· 三级任务「监控经营目标进度」· tid `7709037538740588329` · 隶属专家 AGT-001, AGT-003 · 状态 ready

## 技能说明

经营目标与绩效复盘工作流是「经营管理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖经营目标分解、进度监控、差距预警、复盘归因与改进跟踪的全周期管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **营业日加权时间口径正确** — 复算Q2共61个营业日，4月30日20天、5月15日30天、剩余31天；时间进度32.786885%与49.180328%，明确剔除4个DE/UK假日并集且节点含当日
2. **公司与渠道进度率及状态正确** — 公司进度100.024359%正常；DE 94.041667%预警；UK 107.766667%正常-超前；独立站101.666667%正常；合计用实际合计除以应达合计
3. **两次阈值跨界判定完整** — DE由99.125000%正常向下穿越95%至94.041667%预警；UK由93.787500%预警向上穿越105%至107.766667%正常-超前；独立站不跨界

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

- 本地安装：`cp -r xpert-skills/7709037538740588329 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037538740588329/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
