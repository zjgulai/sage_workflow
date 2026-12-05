---
name: xpert-7709037442859355967
description: " 触发：测算跨境税费影响、跨境价格与汇率工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037442859355967"
  s2: "跨境价格与汇率工作流"
  s3: "测算跨境税费影响"
  experts: ["AGT-026", "AGT-042"]
  source: xpert-answer-pack
---
# 测算跨境税费影响

> 二级工作流「跨境价格与汇率工作流」· 三级任务「测算跨境税费影响」· tid `7709037442859355967` · 隶属专家 AGT-026, AGT-042 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **测算口径与TAX-01~09规则体系正确** — 严格执行纯USD口径（基准日2025-11-05，CNY参考7.10）；FBA按FOB完税价（采购+集港分摊）计税并分摊MPF（0.3464%，单票$32.71~$634.62）与HMF（0.125%）；Shopify直邮按零售价P计税且不…
2. **关税阶梯与批次MPF/HMF分摊复算准确** — 准确复算12个SKU MFN+301+对等三层税率（0.0%~64.9%）及3票FBA整柜合计：20,800件、FOB $323,640.00、实际MPF $944.45（Entry-A下限$32.71/B线性$277.12/C上限$634…
3. **渠道税负对比与$800 de minimis失效测算准确** — 正确对比基准期直邮($0) vs 新政专线DDP（P×新政总税率+$2.62）vs 邮政惩罚税（max(P×54%,$25)，临界包裹价$46.30），量化辅食机FM-02直邮税$36.57（邮政$37.26）为FBA $12.15的3.0…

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

- 本地安装：`cp -r xpert-skills/7709037442859355967 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037442859355967/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
