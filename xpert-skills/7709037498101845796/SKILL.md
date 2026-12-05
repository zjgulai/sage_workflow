---
name: xpert-7709037498101845796
description: " 触发：测算跨境税费影响、跨境价格与汇率工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037498101845796"
  s2: "跨境价格与汇率工作流"
  s3: "测算跨境税费影响"
  experts: ["AGT-026", "AGT-042"]
  source: xpert-answer-pack
---
# 测算跨境税费影响

> 二级工作流「跨境价格与汇率工作流」· 三级任务「测算跨境税费影响」· tid `7709037498101845796` · 隶属专家 AGT-026, AGT-042 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **汇率基线与1210综合税公式正确** — 正确引用EUR/CNY=7.80、USD/CNY=7.10；完税价格=申报售价+境内段前运费保费；1210综合税率=((消费税+13%)/(1-消费税))×0.7，常规9.10%(9.1000%)、触发15%消费税为23.06%(23.05…
2. **消费税阈值跳档与含运保临界判例准确** — 识别洗护护肤类按完税价格触发15%消费税条件（≥¥10.00/ml或≥¥15.00/g）：FC-30(¥9.80/ml)未触发→9.10%(¥26.75)；FC-30P(298+17=¥315→¥10.50/ml)触发→23.06%(¥72…
3. **一般贸易对比税率与1210单件节税复算准确** — 按附件02 MFN关税(6.5%~15%)及法定公式=MFN+(1+MFN)×(消费税+13%)/(1-消费税)复算12个SKU一般贸易税率（20.345%~41.5824%）及单件节税额（合规SKU节税¥14.17~¥442.32，税率差…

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

- 本地安装：`cp -r xpert-skills/7709037498101845796 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037498101845796/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
