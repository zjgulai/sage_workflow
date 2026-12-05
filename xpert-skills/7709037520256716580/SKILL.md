---
name: xpert-7709037520256716580
description: " 触发：转换采购计划需求、采购订单管理工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037520256716580"
  s2: "采购订单管理工作流"
  s3: "转换采购计划需求"
  experts: ["AGT-015"]
  source: xpert-answer-pack
---
# 转换采购计划需求

> 二级工作流「采购订单管理工作流」· 三级任务「转换采购计划需求」· tid `7709037520256716580` · 隶属专家 AGT-015 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **转换范围与计划明细台账完整性** — 正确识别本次转换为2026年4月采购计划（2026-04-01至2026-04-30共30天）、计划需求行96条=正常转换94条+异常隔离2条、26个SKU主数据、5家供应商、2个仓库，逐条使用计划行号、SKU、品类、需求仓、需求日期、交货…
2. **量纲换算口径执行与溢出控制** — 正确执行计划行级量纲换算：折算采购量=需求量÷换算率向上取整（ROUNDUP）为整数采购单位，溢出量=折算采购量×换算率-需求量；换算只在计划行级执行一次，合并、补足、拆分不重复换算；零溢出行（需求量恰为换算率整数倍）正常转换不剔除。
3. **合并规则执行与计数守恒** — 正确执行同供应商+同需求仓+同交货旬+同SKU合并：94条正常行合并为61个转换行，需求量、折算采购量、溢出量分别累加，来源行数计数、来源行号留痕；21个合并行来源行数≥2，合并压缩率35.106400%；合并行来源计数合计=94守恒。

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

- 本地安装：`cp -r xpert-skills/7709037520256716580 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037520256716580/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
