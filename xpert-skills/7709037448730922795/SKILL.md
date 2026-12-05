---
name: xpert-7709037448730922795
description: " 触发：评估会员体系贡献、会员体系与权益工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037448730922795"
  s2: "会员体系与权益工作流"
  s3: "评估会员体系贡献"
  experts: ["AGT-034", "AGT-039"]
  source: xpert-answer-pack
---
# 评估会员体系贡献

> 二级工作流「会员体系与权益工作流」· 三级任务「评估会员体系贡献」· tid `7709037448730922795` · 隶属专家 AGT-034, AGT-039 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **口径与窗口正确** — 以附件04 EV-01~05为准：W=2024-11-01~2025-10-31（365天）、B=2023-11-01~2024-10-31（366天）；队列=W内≥1笔消费的活跃买家（会员40,200/非会员41,260）；会员指标只计入…
2. **同口径指标计算正确** — 复购率=窗口内≥2单买家÷活跃买家n；客单价=窗口GMV÷窗口订单数；年化频次=订单数÷n÷天数×365；年化LTV=GMV÷n÷天数×365；分母统一为活跃买家n
3. **T3严格同口径对比正确** — 只取T3老会员（会员窗口=365天）与非会员（365天）做严格同窗口对比：合计年化LTV 3,602 vs 1,425（+152.9%）、复购率75.2% vs 41.5%、频次2.96 vs 1.81、客单价1,216 vs 789；分层…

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

- 本地安装：`cp -r xpert-skills/7709037448730922795 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037448730922795/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
