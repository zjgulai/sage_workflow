---
name: xpert-7709037434089131818
description: " 触发：监控实验运行质量、业务实验与因果评估工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037434089131818"
  s2: "业务实验与因果评估工作流"
  s3: "监控实验运行质量"
  experts: ["AGT-035"]
  source: xpert-answer-pack
---
# 监控实验运行质量

> 二级工作流「业务实验与因果评估工作流」· 三级任务「监控实验运行质量」· tid `7709037434089131818` · 隶属专家 AGT-035 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **监控范围与小时级索引完整性** — 正确建立2025-11-10 00:00至2025-11-11 23:00共48个小时批次索引，逐小时核对A/B UV、UV小时次、大促阶段、bucket版本、数据质量、批次延迟和缺失分钟；总UV小时次319,196，A组159,277，B…
2. **滚动6小时SRM计算与等级判定** — 正确计算43个滚动6小时SRM窗口，输出观察值、期望值、卡方分项、卡方统计量、p值、A组占比、等级和处置要求；稳定36、关注3、预警2、严重预警2。
3. **bucket缓存漂移根因与峰值冲击区隔** — 正确识别11-10 18:00-23:00预热峰值期间bucket缓存漂移：严重预警窗口为2025-11-10 17:00~2025-11-10 22:00 χ²=10.894/p=0.000965；2025-11-10 18:00~202…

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

- 本地安装：`cp -r xpert-skills/7709037434089131818 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037434089131818/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
