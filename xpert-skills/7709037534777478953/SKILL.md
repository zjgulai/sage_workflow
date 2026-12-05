---
name: xpert-7709037534777478953
description: " 触发：测算采购总拥有成本、采购谈判与合同工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037534777478953"
  s2: "采购谈判与合同工作流"
  s3: "测算采购总拥有成本"
  experts: ["AGT-015", "AGT-043"]
  source: xpert-answer-pack
---
# 测算采购总拥有成本

> 二级工作流「采购谈判与合同工作流」· 三级任务「测算采购总拥有成本」· tid `7709037534777478953` · 隶属专家 AGT-015, AGT-043 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **TCO核算口径与汇率基准正确** — 统一采用USD为主口径，基准汇率USD/CNY=7.10、EUR/CNY=7.80（隐含EUR/USD=1.0986），WACC=6.50%/365天；严格区分US FOB完税价与DE/UK CIF完税价，可抵扣VAT（DE 19%/UK …
2. **C1采购基准价与术语对齐准确** — 正确折算CNY/EUR报价至USD并补齐EXW/FCA离岸段费用得C1：BB-1000 SUP-01=$78.46、SUP-02=$81.50、SUP-03=$99.52、SUP-04=$87.50；FM-02 SUP-02=$23.80、…
3. **C2头程海空运与清关复算准确** — 正确应用OTD触发空运比（≥96%→0%、[92%,96%)→5%、<92%→12%）、空运计费重MAX(实重,ROUND(CBM×167,2))及CIF不重复计海运费规则；BB-1000 SUP-01 C2达US $30.12/DE $3…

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

- 本地安装：`cp -r xpert-skills/7709037534777478953 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037534777478953/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
