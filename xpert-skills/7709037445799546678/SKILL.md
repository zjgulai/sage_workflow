---
name: xpert-7709037445799546678
description: " 触发：核验商品检验报告、商品质量标准工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037445799546678"
  s2: "商品质量标准工作流"
  s3: "核验商品检验报告"
  experts: ["AGT-018"]
  source: xpert-answer-pack
---
# 核验商品检验报告

> 二级工作流「商品质量标准工作流」· 三级任务「核验商品检验报告」· tid `7709037445799546678` · 隶属专家 AGT-018 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **T1批次一致性核对结果正确** — 对6份报告逐份核对批号追溯链与日期链，识别3项不一致：RPT-104样品批号PB20251112A2≠检验批号PB20251105A2（张冠李戴）、RPT-105签发2025-11-26晚于发货2025-11-24、RPT-106报告生产日…
2. **T2抽样方案符合性结果正确** — 按批量→样本量对照表核对6份报告，识别RPT-105批量6200件要求n=20实际仅16样本量不足；按8项必检项目清单核对，识别RPT-103漏检「回渗量」仅检7项；其余4份符合
3. **T3数据真实性判例识别正确** — 按J1~J4扫描83样本×8指标，识别5项判例：RPT-106回渗量8样本全=0.6g（σ=0同值复制嫌疑）、RPT-103粘合强度13样本全=3.2N/25mm（σ=0同值复制嫌疑）、RPT-105样品3=样品11全部8项指标值完全相同（…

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

- 本地安装：`cp -r xpert-skills/7709037445799546678 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037445799546678/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
