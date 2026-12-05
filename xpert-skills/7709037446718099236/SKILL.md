---
name: xpert-7709037446718099236
description: " 触发：制定品牌传播主题、品牌定位与传播规划工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037446718099236"
  s2: "品牌定位与传播规划工作流"
  s3: "制定品牌传播主题"
  experts: ["AGT-029"]
  source: xpert-answer-pack
---
# 制定品牌传播主题

> 二级工作流「品牌定位与传播规划工作流」· 三级任务「制定品牌传播主题」· tid `7709037446718099236` · 隶属专家 AGT-029 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **品牌资产盘点范围与索引完整性** — 正确识别30项品牌资产，逐项使用资产编号、资产类型、资产名称、说明、责任组、五维原始评分、年度触点数和证据位置建立底稿，无遗漏、无重复、无串项。
2. **资产强度评分与分级准确性** — 按消费者识别25%、差异化20%、年度相关性25%、跨场景延展20%、合规适配10%实算资产强度；核心资产5项、重点资产13项、培育资产11项、观察资产1项；平均分4.050000。
3. **主题候选六维评分与排名** — 正确对12个候选按战略契合20%、资产承接20%、人群共鸣18%、差异化16%、年度延展16%、执行可行10%实算综合分；C01得分4.740000排名第1；C03得分4.200000但合规阻断。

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

- 本地安装：`cp -r xpert-skills/7709037446718099236 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037446718099236/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
