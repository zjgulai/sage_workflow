---
name: xpert-7709037477777198884
description: " 触发：定义客户阶段目标、客户生命周期运营工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037477777198884"
  s2: "客户生命周期运营工作流"
  s3: "定义客户阶段目标"
  experts: ["AGT-034"]
  source: xpert-answer-pack
---
# 定义客户阶段目标

> 二级工作流「客户生命周期运营工作流」· 三级任务「定义客户阶段目标」· tid `7709037477777198884` · 隶属专家 AGT-034 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **口径与处理顺序正确** — 以附件03 MB-001~010为准：有效订单=2025统计窗内状态=已完成订单（已退款/已取消剔除）；新等级按铂金→金卡→银卡→普卡顺序判定命中即止；基期2026-01-01；占比分母=会员总数120；金额USD
2. **重新定级结果正确** — 对120名会员按MB-002重新定级：新基期分布=普卡40/银卡45/金卡25/铂金10；金卡与铂金须同时满足GMV与订单数双门槛（金卡≥$300且≥3单、铂金≥$800且≥6单）
3. **边界值与退款处理正确** — 边界归属全部正确：M049 GMV=100.00→银卡、M092=300.00(3单)→金卡、M111=800.00(6单)→铂金；M048=299.90差$0.10→银卡、M091=799.50(8单)→金卡；失效单剔除正确：M038复购…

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

- 本地安装：`cp -r xpert-skills/7709037477777198884 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037477777198884/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
