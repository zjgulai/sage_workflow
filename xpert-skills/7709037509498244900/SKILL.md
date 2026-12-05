---
name: xpert-7709037509498244900
description: " 触发：评估促销增量效果、促销与折扣管理工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037509498244900"
  s2: "促销与折扣管理工作流"
  s3: "评估促销增量效果"
  experts: ["AGT-026"]
  source: xpert-answer-pack
---
# 评估促销增量效果

> 二级工作流「促销与折扣管理工作流」· 三级任务「评估促销增量效果」· tid `7709037509498244900` · 隶属专家 AGT-026 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **增量评估范围与明细台账完整性** — 正确识别本评估期2026-10-21至2026-11-15共26天、基线期2026-09-23至2026-10-20共28天、对照组2026-09-23至2026-11-15共54天，覆盖天猫/京东/抖音3平台×30活动SKU=90个SKU…
2. **对照组分析、自然增长系数与期望值口径** — 正确执行对照组口径：平台自然增长系数=跨品类对照活动期日均GMV÷基线期日均GMV保留6位小数，天猫2.994630、京东2.871792、抖音3.120324；自相蚕食率=同品类对照期望与实际GMV缺口率分平台（天猫7.148100%、京…
3. **增量指标计算与净GMV口径** — 逐格正确计算：增量GMV=活动期GMV−期望GMV、增量净GMV=(活动GMV−活动退款)−(期望GMV−期望退款)、增量销量/买家/新客/复购=活动期合计−期望值、券类成本=平台券+店铺券+跨店满减、促销成本合计=券类成本+平台补贴承担+…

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

- 本地安装：`cp -r xpert-skills/7709037509498244900 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037509498244900/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
