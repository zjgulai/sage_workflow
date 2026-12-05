---
name: xpert-7709037467471892260
description: " 触发：分配部门经营指标、经营目标与绩效复盘工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037467471892260"
  s2: "经营目标与绩效复盘工作流"
  s3: "分配部门经营指标"
  experts: ["AGT-001", "AGT-003"]
  source: xpert-answer-pack
---
# 分配部门经营指标

> 二级工作流「经营目标与绩效复盘工作流」· 三级任务「分配部门经营指标」· tid `7709037467471892260` · 隶属专家 AGT-001, AGT-003 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **季度渠道GMV与订单目标闭合** — Amazon 15,288,000.00+TikTok 9,504,000.00+独立站 7,752,000.00=32,544,000.00元；订单58,800+43,200+22,800=124,800
2. **季节系数与月度排产正确** — 系数0.90/1.00/1.10归一化为30.000000%/33.333333%/36.666667%；月度订单37,440/41,600/45,760
3. **GMV到订单的客单价桥接正确** — Amazon 15,288,000.00/260.00=58,800；TikTok 9,504,000.00/220.00=43,200；独立站 7,752,000.00/340.00=22,800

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

- 本地安装：`cp -r xpert-skills/7709037467471892260 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037467471892260/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
