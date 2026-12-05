---
name: xpert-7709037546000551734
description: " 触发：评估搜索流量转化、搜索与站内流量运营工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037546000551734"
  s2: "搜索与站内流量运营工作流"
  s3: "评估搜索流量转化"
  experts: ["AGT-022", "AGT-032"]
  source: xpert-answer-pack
---
# 评估搜索流量转化

> 二级工作流「搜索与站内流量运营工作流」· 三级任务「评估搜索流量转化」· tid `7709037546000551734` · 隶属专家 AGT-022, AGT-032 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **词级台账范围与索引完整性** — 正确识别200个搜索词台账（品牌词16/品类词52/属性词56/场景词30/长尾词46），逐词使用词ID、搜索词、词类别、体量档、搜索次数、搜索UV、零结果次数、曝光PV、点击PV、点击UV、订单数、成交件数、成交金额与证据位置建立索引，无…
2. **词级三规则低效判定** — 正确识别词级低效31词：W-LOW-01高曝光低点击18词（搜索UV≥800且CTR<4.00%）、W-LOW-02高点击低转化8词（点击UV≥200且CVR<1.20%）、W-LOW-03零结果词8词（零结果次数≥30且零结果率≥50.0…
3. **页级两规则低效判定** — 正确识别页级低效2页：P-LOW-01高入口低点击2页（入口UV≥20000且点击UV/入口UV<8.00%）、P-LOW-02高点击低转化1页（点击UV≥800且成交UV/点击UV<1.50%）；每页命中规则数0-2。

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

- 本地安装：`cp -r xpert-skills/7709037546000551734 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037546000551734/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
