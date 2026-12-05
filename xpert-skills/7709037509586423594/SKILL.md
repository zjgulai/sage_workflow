---
name: xpert-7709037509586423594
description: " 触发：监控商品动销表现、商品生命周期管理工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037509586423594"
  s2: "商品生命周期管理工作流"
  s3: "监控商品动销表现"
  experts: ["AGT-017"]
  source: xpert-answer-pack
---
# 监控商品动销表现

> 二级工作流「商品生命周期管理工作流」· 三级任务「监控商品动销表现」· tid `7709037509586423594` · 隶属专家 AGT-017 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **SKU总账与月度数据索引完整性** — 正确识别2026-09月度复盘批次共60个在售SKU，逐条使用SKU编号、类目、运营组、售价、销量、有销天数、月末库存件数、库龄天数、最后销售日、销售成本、月末库存成本、上月销售额和去年同期销售额建立索引，无遗漏、无重复、无串项。
2. **ABC分层判定与恰压线边界** — 正确识别ABC分层：A类·畅销12个、B类·平销30个、C类·滞销18个；当月销售额≥50000元判A类、≥10000元且<50000元判B类、<10000元判C类；销售额50000元判A类恰压线、10000元判B类恰压线。
3. **三维健康度评分计算** — 正确计算动销率得分（有销天数≥28/21/14/7/1天分档为100/80/60/40/20/0）、周转得分（DIO≤30/45/60/90/120天分档为100/80/60/40/20/0）、毛利贡献得分（毛利占比≥5%/3%/2%/1%…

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

- 本地安装：`cp -r xpert-skills/7709037509586423594 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037509586423594/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
