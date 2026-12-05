---
name: xpert-7709037467139641142
description: " 触发：制定目标市场进入方案、目标市场进入工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037467139641142"
  s2: "目标市场进入工作流"
  s3: "制定目标市场进入方案"
  experts: ["AGT-024"]
  source: xpert-answer-pack
---
# 制定目标市场进入方案

> 二级工作流「目标市场进入工作流」· 三级任务「制定目标市场进入方案」· tid `7709037467139641142` · 隶属专家 AGT-024 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **方案口径与三年目标正确** — 以附件02 RM-01~08为准：规划期2026-2028三年；GMV=订单×综合客单价→Y1 477万/Y2 1176万/Y3 2360万美元，合计4013万；订单18/42/80万单合计140万；目标含GMV增长+贡献利润转正+渠道控制…
2. **渠道模式演进路线正确** — 三阶段份额矩阵：Y1联营=经销商68%+ML代运营32%（直营0%）；Y2混合=经销商45%+ML直营30%+AMZ18%+DTC7%（直营55%）；Y3直营主导=经销商25%+ML34%+AMZ24%+DTC17%（直营75%）；净实现率…
3. **阶段门槛判定与预案正确** — G1（2027-01评估2026-Q4）：单季GMV=477×35%=166.95万美元≥150万且DIST-01综合评分86.8≥85→达标；G2（2028-01评估2027全年）：直营占比55%≥50%且直营月均订单=42万×55%÷1…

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

- 本地安装：`cp -r xpert-skills/7709037467139641142 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037467139641142/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
