---
name: xpert-7709037509497524004
description: " 触发：评估门店促销效果、门店促销执行工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037509497524004"
  s2: "门店促销执行工作流"
  s3: "评估门店促销效果"
  experts: ["AGT-026", "AGT-025"]
  source: xpert-answer-pack
---
# 评估门店促销效果

> 二级工作流「门店促销执行工作流」· 三级任务「评估门店促销效果」· tid `7709037509497524004` · 隶属专家 AGT-026, AGT-025 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **双基准与评估口径正确** — 三期口径正确：促销期2025-11-14~11-23、基期2025-10-17~10-26、去年同期2024-11-15~11-24（均10天）；促销店8家（A3/B3/C2）+对照店4家未参促；基期B=1,465,100元、促销期P=2,…
2. **销售增量测算正确** — 名义增幅=2,238,878/1,465,100−1=+52.8%；DID净增幅=52.8%−4.11%=+48.7%；净增额=713,564元；去年同期同比+64.5%（含店均成长+7.66%）
3. **毛利影响测算正确** — 基期毛利544,341元（37.15%）→促销毛利749,513元（33.48%）；名义增量+205,172元，DID增量+182,800元；毛利率稀释3.67pp≤6pp警戒线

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

- 本地安装：`cp -r xpert-skills/7709037509497524004 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037509497524004/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
