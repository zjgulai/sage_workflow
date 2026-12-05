---
name: xpert-7709037483140599595
description: " 触发：执行商品渠道下架、商品下架与召回协同工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037483140599595"
  s2: "商品下架与召回协同工作流"
  s3: "执行商品渠道下架"
  experts: ["AGT-020", "AGT-017"]
  source: xpert-answer-pack
---
# 执行商品渠道下架

> 二级工作流「商品下架与召回协同工作流」· 三级任务「执行商品渠道下架」· tid `7709037483140599595` · 隶属专家 AGT-020, AGT-017 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **下架范围与错杀核验正确** — 识别17个listing组合=召回线NB-DB02-S/M/L×5渠道站点15个+合规线SW-60、BB-Rain×AMZ-EU 2个；波次指派W1=8（AMZ-EU 5+SHOP-EU 3）、W2=9（AMZ-US 3+TTS-US 3+…
2. **波次与时区口径正确** — W1欧洲波=UTC 2026-01-09 01:00-03:00（CET 02:00-04:00），W2美洲波=UTC 07:00-09:30（EST 02:00-04:30 / PST 前日23:00-01:30）；窗口判定以平台回执时间…
3. **前置冻结核验完整** — T-1前置冻结：库存冻结17/17完成合计1,299件（按仓=FBA欧洲539+FBA美西440+德国海外仓75+美东海外仓245）；关联推广单元22个中21个在UTC 01-08 18:00前暂停完成，AMZ-US NB-DB02-M对应…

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

- 本地安装：`cp -r xpert-skills/7709037483140599595 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037483140599595/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
