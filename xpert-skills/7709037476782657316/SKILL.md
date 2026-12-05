---
name: xpert-7709037476782657316
description: " 触发：核验客户身份一致性、客户分层与画像工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037476782657316"
  s2: "客户分层与画像工作流"
  s3: "核验客户身份一致性"
  experts: ["AGT-034", "AGT-006"]
  source: xpert-answer-pack
---
# 核验客户身份一致性

> 二级工作流「客户分层与画像工作流」· 三级任务「核验客户身份一致性」· tid `7709037476782657316` · 隶属专家 AGT-034, AGT-006 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **规范化口径执行正确** — 按附件03四类规范化规则逐项执行并给出命中判定：邮箱（gmail/googlemail去点+去+别名+域归并，非gmail域不去点）命中4对；手机号（去分隔符保国码，=国内手机号或=海外联系号均命中）命中6对；证件（大写去空格，=身份证或=…
2. **证据命中矩阵正确** — 10对×EV-01~07逐项命中判定正确：P-01七项全中；P-02中DOC/PHN/PAY/ADR/NAM（EML✗DEV✗）；P-03中DOC/NAM/PHN/ADR/DEV（EML✗PAY✗）；P-04中PAY/ADR/DEV；P-0…
3. **置信度评分可复算** — 按EV-01~07权重（PAY30/DOC25/PHN15/DEV10/EML8/ADR7/NAM5，合计100）豁免后加权求和：P-01=100、P-02=82、P-03=62、P-04=40、P-05=90、P-06=45、P-07=6…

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

- 本地安装：`cp -r xpert-skills/7709037476782657316 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037476782657316/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
