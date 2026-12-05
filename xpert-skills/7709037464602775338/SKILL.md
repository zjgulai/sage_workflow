---
name: xpert-7709037464602775338
description: " 触发：制定店铺流量计划、店铺经营计划工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037464602775338"
  s2: "店铺经营计划工作流"
  s3: "制定店铺流量计划"
  experts: ["AGT-021", "AGT-001"]
  source: xpert-answer-pack
---
# 制定店铺流量计划

> 二级工作流「店铺经营计划工作流」· 三级任务「制定店铺流量计划」· tid `7709037464602775338` · 隶属专家 AGT-021, AGT-001 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **基线GMV分解链勾稽正确** — 明确基线1,680,000 UV、56,718单、GMV 7,718,421元；整体转化率3.376%、客单价136.08元；五组渠道UV、订单、GMV合计均闭合：搜索655,200/29,140/3,931,960，推荐638,400/1…
2. **结构健康诊断完整准确** — 明确推荐38.0%超出34.0%上限4.0个百分点，内容13.0%低于15.0%下限2.0个百分点；付费依赖27.5%超出24.0%上限；详情页到达率68.87%低于72%，加购率7.344%低于8.0%，跳出率40.84%高于38%；指出…
3. **搜索词型诊断与自然搜索方案正确** — 品牌词UV 275,184，占搜索UV 42.0%，订单13,104，占搜索订单44.97%；场景/问题词UV 124,488，占19.0%；目标品牌词UV占比降至36.0%、场景/问题词升至24.0%；自然搜索445,200→504,00…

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

- 本地安装：`cp -r xpert-skills/7709037464602775338 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037464602775338/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
