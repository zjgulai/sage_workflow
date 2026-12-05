---
name: xpert-7709037529601199935
description: " 触发：提交销售订单审批、销售订单与回款工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037529601199935"
  s2: "销售订单与回款工作流"
  s3: "提交销售订单审批"
  experts: ["AGT-025", "AGT-040"]
  source: xpert-answer-pack
---
# 提交销售订单审批

> 二级工作流「销售订单与回款工作流」· 三级任务「提交销售订单审批」· tid `7709037529601199935` · 隶属专家 AGT-025, AGT-040 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **金额分级基准层级判定正确** — 明确<50,000→L1主管/50,000~200,000→L2总监/≥200,000→L3总经理；SO-2025-1101(46,800.00)/SO-2025-1106(36,900.00)→L1基准；SO-2025-1102/1105…
2. **信用额度占用校验口径与结果正确** — 本单信用占用=订单总额×(1-预付比例）；同一客户本批次多单按订单号升序累计占用；在途敞口+累计占用≤授信额度为通过；SO-2025-1103=120,000.00+211,500.00=331,500.00>280,000.00不通过，其…
3. **特殊条款两级判定正确** — 轻度超限=折扣率>上限且≤上限+5pct/账期>常规且≤常规+30天/预付<下限且≥下限-10pct；严重越界=任一条款超出升级区间不得提交；SO-2025-1104折扣9%、SO-2025-1107账期60天、SO-2025-1112账期…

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

- 本地安装：`cp -r xpert-skills/7709037529601199935 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037529601199935/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
