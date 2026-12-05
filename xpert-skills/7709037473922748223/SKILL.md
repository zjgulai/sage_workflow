---
name: xpert-7709037473922748223
description: " 触发：清洗商品销量历史、需求预测工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037473922748223"
  s2: "需求预测工作流"
  s3: "清洗商品销量历史"
  experts: ["AGT-016"]
  source: xpert-answer-pack
---
# 清洗商品销量历史

> 二级工作流「需求预测工作流」· 三级任务「清洗商品销量历史」· tid `7709037473922748223` · 隶属专家 AGT-016 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **覆盖矩阵与批次范围完整性** — 正确建立10个SKU×36个月=360个单元格的覆盖矩阵，区分在售316个、未上市44个、缺失10个、正常上报306个；在售=正常+缺失、总数=在售+未上市，计数闭合，无遗漏无重复。
2. **缺失值清洗与填充策略分歧** — 正确处理缺失10个月：断货归零5个月、系统漏采插值3个月、爬坡期插值2个月；同一SKU相邻缺失月可分别适用断货归零与插值（MISS-05分歧裁决），如BB-F02 2024-10断货归零与2024-11漏采插值并存。
3. **异常值识别与恰压线判定** — 正确识别录入错误1个月、金额还原2个月；一次性大单剔除3个事件共1060件；恰压线保留1个月（=3倍中位数）、无证据保留1个月。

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

- 本地安装：`cp -r xpert-skills/7709037473922748223 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037473922748223/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
