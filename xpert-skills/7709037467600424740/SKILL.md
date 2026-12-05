---
name: xpert-7709037467600424740
description: " 触发：划分商家经营层级、商家分层经营工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037467600424740"
  s2: "商家分层经营工作流"
  s3: "划分商家经营层级"
  experts: ["AGT-024", "AGT-021"]
  source: xpert-answer-pack
---
# 划分商家经营层级

> 二级工作流「商家分层经营工作流」· 三级任务「划分商家经营层级」· tid `7709037467600424740` · 隶属专家 AGT-024, AGT-021 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **模型口径与权重规则正确** — 正确采用 TIER-01/02 口径：锚点 2025-12-01、近90天（2025-09-02~2025-11-30）P1/P2/P3 三周期；四维权重 D1规模35（月均净GMV25+动销SKU10）+D2增长25（环比15+新客10）…
2. **D1规模与D2增长维度复算准确** — 28家商家月均净GMV（全池月均合计 13,464,000元、90天总净GMV 40,392,000元）、动销SKU数、GMV环比增速与新客贡献比均从附件02/04复算无误，D1/D2得分准确（如 M01=35/23、M05=31/25、M…
3. **D3体验履约与D4货品内容复算准确** — 28家48h准时发货率（90天48h揽收单数之和÷总应发货单数之和）、净退款率（总退款÷总毛GMV）、综合DSR（三项均值）、新品动销占比（新品动销SKU÷总动销SKU）与内容达标率（有效自播与短视频合计÷60次）及D3/D4得分完全正确（…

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

- 本地安装：`cp -r xpert-skills/7709037467600424740 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037467600424740/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
