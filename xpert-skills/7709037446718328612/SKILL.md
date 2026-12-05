---
name: xpert-7709037446718328612
description: " 触发：评估商家层级迁移、商家分层经营工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037446718328612"
  s2: "商家分层经营工作流"
  s3: "评估商家层级迁移"
  experts: ["AGT-024", "AGT-021"]
  source: xpert-answer-pack
---
# 评估商家层级迁移

> 二级工作流「商家分层经营工作流」· 三级任务「评估商家层级迁移」· tid `7709037446718328612` · 隶属专家 AGT-024, AGT-021 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **规则体系与评估窗口口径正确** — 严格采用锚点2025-12-01（Q3=2025-07~09三月均值、Q4=2025-10~11两月均值）及MIG-01~08规则：四维权重35/25/25/15、S/A/B/C/D五层门槛、R1/R2/R3红线及保护期规则准确无误
2. **基础指标与四维综合分复算准确** — 30家商家月均净GMV（支付GMV-退款）、环比增速、90天复购率、动销SKU率、履约体验分、合规扣分及Q4四维总分全部由附件02/03/04明细准确复算（如M-01=97/M-06=100/M-15=89/M-03=75/M-04=58/…
3. **硬门槛卡档校验准确（防高分低规模/高规模低体验）** — 正确执行MIG-02双硬门槛（综合分、Q4月均净GMV、履约体验分取较低可达层级），准确识别2例硬门槛卡档判例：M-15（总分89初判S但GMV46万卡B）与M-16（77分且GMV62万达A但履约78.5卡B）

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

- 本地安装：`cp -r xpert-skills/7709037446718328612 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037446718328612/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
