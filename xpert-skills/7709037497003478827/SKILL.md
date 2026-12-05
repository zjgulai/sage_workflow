---
name: xpert-7709037497003478827
description: " 触发：采集目标市场价格、跨境价格与汇率工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037497003478827"
  s2: "跨境价格与汇率工作流"
  s3: "采集目标市场价格"
  experts: ["AGT-026", "AGT-042"]
  source: xpert-answer-pack
---
# 采集目标市场价格

> 二级工作流「跨境价格与汇率工作流」· 三级任务「采集目标市场价格」· tid `7709037497003478827` · 隶属专家 AGT-026, AGT-042 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **汇率、VAT剔除与规格折算口径正确** — 正确引用交叉汇率GBP/EUR=1.1731（源自EUR/CNY=7.80、GBP/CNY=9.15），按国家×品类VAT映射（DE 19%/7%、FR 20%/5.5%、IT 22%/10%、UK 20%/5%安全座椅/0%睡袋与辅食）执…
2. **会员价与运费口径对齐准确** — 正确执行EUR-02：Amazon Prime及免费注册会员（通用可及）取会员价且运费计0；P12（Windeln.de BF-150）会员价€15.90属满€150受限门槛不采信，回退取现价€17.40+运费€2.90=€20.30（折算…
3. **四类脏数据清洗与边界保留准确** — 从44条原始样本中精准剔除8条脏数据（OUT_OF_STOCK_SPIKE: P06/P18；STALE_SNAPSHOT: P10/P40；REFURBISHED_USED: P17/P31；CURRENCY_MISLABEL: P26/…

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

- 本地安装：`cp -r xpert-skills/7709037497003478827 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037497003478827/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
