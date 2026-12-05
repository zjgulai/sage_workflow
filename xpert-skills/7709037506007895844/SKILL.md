---
name: xpert-7709037506007895844
description: " 触发：测算会员权益成本、会员体系与权益工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037506007895844"
  s2: "会员体系与权益工作流"
  s3: "测算会员权益成本"
  experts: ["AGT-034", "AGT-039"]
  source: xpert-answer-pack
---
# 测算会员权益成本

> 二级工作流「会员体系与权益工作流」· 三级任务「测算会员权益成本」· tid `7709037506007895844` · 隶属专家 AGT-034, AGT-039 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **人群规模与经营基数推导正确** — 年均人数=（2025末+2026末）/2：普通161,120/银卡25,200/金卡8,840/黑卡1,650，合计196,810；2026末207,620由增长率12%/10%/8%/20%推导；年GMV=年均人数×人均GMV=14,50…
2. **券类成本公式与分层正确** — 券成本=人数×张数×面额×核销率×毛利率40%：普通87.00万（3×15元×30%）、银卡35.28万（4×25元×35%）、金卡33.95万（6×40元×40%）、黑卡8.91万（6×50元×45%），合计165.14万元
3. **积分类成本公式与分层正确** — 积分成本=GMV(元)×积分系数÷100×积分成本率22%（=兑付率55%×毛利率40%）：系数普通1.0/银1.5/金2.0/黑3.0；普通31.90万、银卡28.27万、金卡27.23万、黑卡21.78万，合计109.18万元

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

- 本地安装：`cp -r xpert-skills/7709037506007895844 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037506007895844/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
