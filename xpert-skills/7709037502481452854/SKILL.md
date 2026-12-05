---
name: xpert-7709037502481452854
description: " 触发：采集目标市场价格、跨境价格与汇率工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037502481452854"
  s2: "跨境价格与汇率工作流"
  s3: "采集目标市场价格"
  experts: ["AGT-026", "AGT-042"]
  source: xpert-answer-pack
---
# 采集目标市场价格

> 二级工作流「跨境价格与汇率工作流」· 三级任务「采集目标市场价格」· tid `7709037502481452854` · 隶属专家 AGT-026, AGT-042 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **双时间窗口严格分离执行** — 严格隔离日常窗口（2025-11-18~20，有效20条）与双11大促窗口（2025-11-11，有效14条），分别输出双价带与配对大促深度，未跨窗口混算均值或中位数
2. **三币种基准汇率与规格归一化准确** — 按SGD=5.32、MYR=1.62、THB=0.208将本币折算CNY，并按标准规格÷实售规格完成108片/88片/480抽/300ml/500ml多规格线性折算
3. **平台补贴券与商家店铺券严格拆分** — 商家店铺券从卖家净价扣减（且未达门槛记0：REC-16/REC-22均扣0），平台补贴券仅从消费者到手价扣减而不压低卖家净价，且正确应用封顶（REC-39封顶60 THB）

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

- 本地安装：`cp -r xpert-skills/7709037502481452854 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037502481452854/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
