---
name: xpert-7709037487876935487
description: " 触发：监控实验运行质量、业务实验与因果评估工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037487876935487"
  s2: "业务实验与因果评估工作流"
  s3: "监控实验运行质量"
  experts: ["AGT-035"]
  source: xpert-answer-pack
---
# 监控实验运行质量

> 二级工作流「业务实验与因果评估工作流」· 三级任务「监控实验运行质量」· tid `7709037487876935487` · 隶属专家 AGT-035 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **实验边界与周度证据索引完整性** — 正确识别实验编号、50/50分流、21天成熟窗口、最短8周/计划12周、每组2400个成熟样本要求和W01-W10巡检范围，建立分流、成熟、流失、冲击、护栏五类证据索引，无周次、组别、渠道或批次串项。
2. **分流稳定性与累计偏差计算** — 逐周计算累计暴露、实验组累计占比和分流偏差pp；截至W10对照组累计5395人、实验组累计5401人，实验组累计占比50.027788%，最大分流偏差0.118765pp。
3. **成熟期偏差与成熟样本充足性评估** — 按21天成熟窗口逐周计算应成熟、完成测量、成熟完成率和成熟充足率；W10应成熟7594人、完成测量7458人，成熟完成率98.209112%，成熟充足率155.333333%；识别W06成熟完成率87.952559%低于90%严重门。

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

- 本地安装：`cp -r xpert-skills/7709037487876935487 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037487876935487/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
