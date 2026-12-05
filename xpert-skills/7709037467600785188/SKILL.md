---
name: xpert-7709037467600785188
description: " 触发：制定承运商整改计划、承运商管理工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037467600785188"
  s2: "承运商管理工作流"
  s3: "制定承运商整改计划"
  experts: ["AGT-019", "AGT-020"]
  source: xpert-answer-pack
---
# 制定承运商整改计划

> 二级工作流「承运商管理工作流」· 三级任务「制定承运商整改计划」· tid `7709037467600785188` · 隶属专家 AGT-019, AGT-020 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **大促专项范围与预测台账完整性** — 正确识别双12大促专项边界：计划基准日2026-11-24、整改窗口2026-11-25至11-30、活动期2026-12-01至12-13共13天、峰值日2026-12-12、增配服务期16天；覆盖5条核心干线、6家承运商、3类配送产品、…
2. **峰值单量测算与日粒度矩阵** — 逐日复核195行预测明细并构建线路×日期矩阵，正确汇总峰值日全网预测单量318,000单、峰值日预测件数916,960件、活动期总单量2,982,840单、活动期总件数8,601,080件，确认各线路峰值日均为2026-12-12。
3. **承运商×线路分担与需求测算** — 建立8个承运商×线路承运单元，执行分担比例规则：同一线路分担比例合计=100%，该单元峰值日需求件数=线路峰值件数×分担比例（取整）；分线路需求合计=线路峰值件数。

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

- 本地安装：`cp -r xpert-skills/7709037467600785188 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037467600785188/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
