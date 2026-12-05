---
name: xpert-7709037479513739050
description: " 触发：测算跨境税费影响、跨境价格与汇率工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037479513739050"
  s2: "跨境价格与汇率工作流"
  s3: "测算跨境税费影响"
  experts: ["AGT-026", "AGT-042"]
  source: xpert-answer-pack
---
# 测算跨境税费影响

> 二级工作流「跨境价格与汇率工作流」· 三级任务「测算跨境税费影响」· tid `7709037479513739050` · 隶属专家 AGT-026, AGT-042 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **多国VAT差异税率与汇率口径准确** — 正确按附件02与TAX-EU-01/02/03执行EUR/CNY=7.80、GBP/CNY=9.15，且正确映射DE(19%/7%)、FR(20%/5.5%)、IT(22%/10%)、UK(20%/5%/0%)及含税价反算净收与全成本公式
2. **20%粗估误判SKU精准识别与成因拆解** — 按TAX-EU-04（|粗估-真实|≥1.0pct）完整识别23条误判记录：10条虚高预警(全部为IT 22% SKU)与13条虚低错杀(UK 0%/5%及DE 7%/FR 5.5%/IT 10%)，并揭示IT站汇总偏差掩盖内部正负撕裂
3. **同价带与跨站点VAT税负结构对标** — 完成同价带/跨品类VAT占含税价比例及到手净收对比，如IT站€14.99同价下NB-DB01(10% VAT，占比9.09%) vs FW-80(22% VAT，占比18.03%)，及UK睡袋(0%) vs UK床品(20%)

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

- 本地安装：`cp -r xpert-skills/7709037479513739050 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037479513739050/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
