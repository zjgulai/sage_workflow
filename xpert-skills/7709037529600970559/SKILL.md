---
name: xpert-7709037529600970559
description: " 触发：创建采购订单草稿、采购订单管理工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037529600970559"
  s2: "采购订单管理工作流"
  s3: "创建采购订单草稿"
  experts: ["AGT-015"]
  source: xpert-answer-pack
---
# 创建采购订单草稿

> 二级工作流「采购订单管理工作流」· 三级任务「创建采购订单草稿」· tid `7709037529600970559` · 隶属专家 AGT-015 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **专项边界与输入台账完整性** — 正确识别本题为618/新品首发集中备货专项，覆盖20个SKU、3个收货仓、7家协议供应商、60行需求；逐行使用需求行号、仓库、SKU、协议供应商、备货波段、需求数量、首批要求日期、最迟齐货日期建立索引，无遗漏、无重复、无串仓或串供应商。
2. **订货倍数与金额计算准确性** — 逐行按需求量×订货倍数规则计算草稿订货量，并按协议单价、13%税率复算不含税金额、税额和价税合计；净需求量116,780件、草稿订货量119,345件、上调2,565件，不含税5,456,979.50元、税额709,407.34元、价税合计…
3. **批量PO草稿分组与行级追溯** — 严格按同一供应商×同一收货仓合并创建21张批量PO草稿；每张PO保留行级SKU、需求行号、数量、单价、交期和紧急标记，PO行数合计60、订货量合计119,345件、价税合计6,166,386.84元。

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

- 本地安装：`cp -r xpert-skills/7709037529600970559 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037529600970559/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
