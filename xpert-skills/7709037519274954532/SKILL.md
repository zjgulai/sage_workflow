---
name: xpert-7709037519274954532
description: " 触发：调整商品经营策略、商品生命周期管理工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037519274954532"
  s2: "商品生命周期管理工作流"
  s3: "调整商品经营策略"
  experts: ["AGT-017"]
  source: xpert-answer-pack
---
# 调整商品经营策略

> 二级工作流「商品生命周期管理工作流」· 三级任务「调整商品经营策略」· tid `7709037519274954532` · 隶属专家 AGT-017 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **批次范围与异常品索引完整性** — 正确识别2026-04月度动销健康度复盘批次共36个异常SKU，逐条使用SKU编号、品名、类目、渠道、月均销量、当前库存、单位成本、单位售价、复盘异常标记和证据位置建立索引，无遗漏、无重复、无串项。
2. **异常识别口径与四路分流规则适用** — 按附件02规则逐SKU复算分流：P1产品返工（退货率>8%或质量投诉率>3%或评价分<3.8）、P2清仓去化（周转天数>120天且动销率<40%须同时满足）、P3更换供应商（供货达成率<90%或成本偏差率>15%）、P4促销拉动（前三路均不…
3. **四路分流结果正确性与互斥闭合** — 输出互斥分流结果：清仓去化12个、产品返工8个、促销拉动10个、更换供应商6个，合计36闭合；每个SKU恰好一条分流路径，COUNTIF四路合计=总数、V列无空值；多路触发判例按优先级裁决并注明。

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

- 本地安装：`cp -r xpert-skills/7709037519274954532 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037519274954532/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
