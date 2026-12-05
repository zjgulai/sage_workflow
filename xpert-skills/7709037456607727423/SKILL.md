---
name: xpert-7709037456607727423
description: "本地供给运营工作流是「订单与履约」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖本地商家/前置仓网络的入驻配置、在线状态监控、区域供需缺口分析与配送范围治理等原子Skill，交付「可度量、可归因、可干预的本地履约供给结论」。 触发：监控商家在线状态、本地供给运营工作流、本地供给运营专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037456607727423"
  s2: "本地供给运营工作流"
  s3: "监控商家在线状态"
  experts: ["AGT-024", "AGT-020"]
  source: xpert-answer-pack
---
# 监控商家在线状态

> 二级工作流「本地供给运营工作流」· 三级任务「监控商家在线状态」· tid `7709037456607727423` · 隶属专家 AGT-024, AGT-020 · 状态 ready

## 技能说明

本地供给运营工作流是「订单与履约」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖本地商家/前置仓网络的入驻配置、在线状态监控、区域供需缺口分析与配送范围治理等原子Skill，交付「可度量、可归因、可干预的本地履约供给结论」。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **覆盖率口径执行完整性** — 按NIT-01/02口径：值守窗口22:00-06:00=480min/商家夜、8个小时级时段、时段在线率=时段在线min÷60且<50%判离线、单夜覆盖率=Σ时段在线min÷480、周覆盖率=Σ在线min÷3360、分母=在营商家夜
2. **周级评级分级准确** — 28家周级评级与NIT-04阈值一致：A级15家(≥96%)、B级8家([92%,96%))、C级3家([85%,92%))、D级2家(<85%)
3. **D级商家识别与处置** — 识别全部2家D级：AT-06科布社区店（84.1%，人工值守漏管）、SF-05戴利城配送点（83.8%，新店4夜连续120min离线），按NIT-10给出暂停夜间派单+归因报告24h处置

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

- 本地安装：`cp -r xpert-skills/7709037456607727423 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037456607727423/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
