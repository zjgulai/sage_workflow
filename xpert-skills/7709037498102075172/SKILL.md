---
name: xpert-7709037498102075172
description: " 触发：监控活动销售进度、平台活动运营工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037498102075172"
  s2: "平台活动运营工作流"
  s3: "监控活动销售进度"
  experts: ["AGT-026", "AGT-032"]
  source: xpert-answer-pack
---
# 监控活动销售进度

> 二级工作流「平台活动运营工作流」· 三级任务「监控活动销售进度」· tid `7709037498102075172` · 隶属专家 AGT-026, AGT-032 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **监控范围与采集数据完整性** — 正确识别监控期2026-12-10 20:00至2026-12-13 00:00共52个小时桶、3个平台、30个活动SKU、75个SKU×平台监控单元、3,900条小时采集记录；逐条使用单元编码、SKU、平台、小时序号、当小时目标/实时GM…
2. **目标达成率与时间进度差口径** — 按单元汇总52小时累计实时GMV，达成率=累计实时GMV÷单元窗口目标GMV保留6位小数；时间进度差=达成率-1（终点时刻时间进度=100%），负值表示落后；追赶缺口=MAX(目标-实际,0)。
3. **渠道贡献与平台维度拆解** — 按平台汇总窗口目标、累计实时GMV、订单、访客、券核销、退款、库存消耗、达成率、时间进度差、渠道贡献（平台GMV÷全渠道GMV）与预警等级；三平台渠道贡献合计=1.000000。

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

- 本地安装：`cp -r xpert-skills/7709037498102075172 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037498102075172/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
