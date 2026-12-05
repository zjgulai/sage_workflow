---
name: xpert-7709037467471662884
description: " 触发：评估目标市场竞争、目标市场进入工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037467471662884"
  s2: "目标市场进入工作流"
  s3: "评估目标市场竞争"
  experts: ["AGT-024"]
  source: xpert-answer-pack
---
# 评估目标市场竞争

> 二级工作流「目标市场进入工作流」· 三级任务「评估目标市场竞争」· tid `7709037467471662884` · 隶属专家 AGT-024 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **口径与范围正确** — 以附件04 CR-01为准：评估基准日2026-01-15、数据基准期=2025日历年、市场=沙特婴儿纸尿裤+拉拉裤全渠道零售额（百万SAR、含VAT15%）、份额默认零售额口径；分析顺序=市场口径→份额集中度→价格带→空隙判定→评分→成本…
2. **市场规模与细分数字正确** — 零售额1500.0百万SAR、销量2161百万片、片均价0.694SAR、YoY+5.7%；品类=纸尿裤1035(69%)/拉拉裤465(31%)、渠道=线上495(33%)/线下1005(67%)；2026-2028E按CAGR6.4%=…
3. **品牌份额与集中度正确** — 额份额=Pampers37.0/BabyJoy17.0/Fine Baby12.0/其他长尾10.0/Molfix8.0/Huggies6.0/自有5.0/Sanita Bambi5.0（合计100）；CR3=66.0%、CR5=84.0%…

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

- 本地安装：`cp -r xpert-skills/7709037467471662884 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037467471662884/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
