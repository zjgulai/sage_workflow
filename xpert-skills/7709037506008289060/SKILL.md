---
name: xpert-7709037506008289060
description: "商品主数据维护工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商品主数据从采集、核验、关联到发布前的全生命周期质量门禁。 触发：采集商品基础属性、商品主数据维护工作流、商品主数据专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037506008289060"
  s2: "商品主数据维护工作流"
  s3: "采集商品基础属性"
  experts: ["AGT-045"]
  source: xpert-answer-pack
---
# 采集商品基础属性

> 二级工作流「商品主数据维护工作流」· 三级任务「采集商品基础属性」· tid `7709037506008289060` · 隶属专家 AGT-045 · 状态 ready

## 技能说明

商品主数据维护工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商品主数据从采集、核验、关联到发布前的全生命周期质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **治理范围与有效分母正确** — 覆盖附件01全部30个存量在售SKU，并按附件03模板确认应采集有效属性314项次；明确选填A15不计入缺失率分母
2. **缺失认定完整准确** — 检出缺失53项，整体缺失率53/314=16.9%；区分空白49项与无效占位值4项，并识别TBD、未知、-、待补等占位值
3. **条件必填触发判断正确** — 识别TY-E03与HE-T01因带电触发电池类型条件必填，HO-R02因床护栏触发警示语条件必填；不触发或非适用字段不得计入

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

- 本地安装：`cp -r xpert-skills/7709037506008289060 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037506008289060/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
