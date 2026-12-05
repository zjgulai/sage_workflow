---
name: xpert-7709037442859241279
description: " 触发：监控商品组合健康度、商品组合规划工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037442859241279"
  s2: "商品组合规划工作流"
  s3: "监控商品组合健康度"
  experts: ["AGT-008", "AGT-026"]
  source: xpert-answer-pack
---
# 监控商品组合健康度

> 二级工作流「商品组合规划工作流」· 三级任务「监控商品组合健康度」· tid `7709037442859241279` · 隶属专家 AGT-008, AGT-026 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **监控范围与台账完整性** — 正确识别监控期2026-10-01至2026-10-31共31天、5个渠道、6个品类、5档价格带、96个在售SKU、274条铺货记录，逐条使用SKU编码建立索引，无遗漏、无重复、无串项。
2. **SKU经营指标口径与勾稽** — 正确计算本月GMV=Σ渠道GMV、销量、毛利率=（GMV-销量×单位成本）÷GMV、库存周转天数=平均库存×31÷销量、GMV占比=SKU GMV÷全店GMV、月龄=INT((2026-10-31-上新日期)÷30.4375)，比率指标保留…
3. **SKU健康红黄绿判定** — 按附件02阈值判定红/黄/绿：红=毛利率<10%或可售率<80%或周转>120天或汰换候选或月GMV<5,000元；黄=GMV占比<0.08%或毛利率<20%或周转>90天或退货率>6%或新品且占比<0.20%或价差冲突；恰压线按低档，分布…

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

- 本地安装：`cp -r xpert-skills/7709037442859241279 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037442859241279/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
