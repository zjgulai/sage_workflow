---
name: xpert-7709037467471040292
description: " 触发：跟踪数据问题关闭、零售数据治理工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037467471040292"
  s2: "零售数据治理工作流"
  s3: "跟踪数据问题关闭"
  experts: ["AGT-045", "AGT-046"]
  source: xpert-answer-pack
---
# 跟踪数据问题关闭

> 二级工作流「零售数据治理工作流」· 三级任务「跟踪数据问题关闭」· tid `7709037467471040292` · 隶属专家 AGT-045, AGT-046 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **季度范围与五态状态机口径正确** — 正确引用CLZ-01/02：2026Q1在册工单24张、基准日2026-03-31；五态=待认领/处理中/待验收/已关闭/复发重开；待验收可退回处理中，已关闭可因同根因签名复发重开，逾期只是SLA派生标记
2. **SLA控制截止日与逾期天数计算准确** — 正确按CLZ-03/04计算：待认领取认领截止、处理中取关闭SLA截止、待验收取关闭SLA与验收截止较早者、复发重开取复发处置截止；活跃逾期9张且天数为DQ-2026-006=20、DQ-2026-002=14、DQ-2026-017=8、…
3. **SLA督办升级等级与动作匹配** — 按CLZ-05矩阵得出A-红色6（DQ-2026-002/DQ-2026-006/DQ-2026-013/DQ-2026-017/DQ-2026-018/DQ-2026-024）、B-橙色3（DQ-2026-004/DQ-2026-015/…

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

- 本地安装：`cp -r xpert-skills/7709037467471040292 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037467471040292/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
