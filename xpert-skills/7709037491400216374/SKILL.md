---
name: xpert-7709037491400216374
description: " 触发：跟踪库存调拨状态、库存分配与调拨工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037491400216374"
  s2: "库存分配与调拨工作流"
  s3: "跟踪库存调拨状态"
  experts: ["AGT-017", "AGT-020"]
  source: xpert-answer-pack
---
# 跟踪库存调拨状态

> 二级工作流「库存分配与调拨工作流」· 三级任务「跟踪库存调拨状态」· tid `7709037491400216374` · 隶属专家 AGT-017, AGT-020 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **跟踪范围、主数据与事件流水完整性** — 正确识别跟踪快照2026-04-15 18:00、24张调拨单、8个仓库、8条线路、117条节点事件流水；逐单对齐审批、出库、到仓、验收、签收、归档与异常结案时间，无遗漏、无重复、无串单。
2. **调拨单状态机判定准确性** — 按审批→出库→在途→入库→签收→关闭单向链逐单判定当前状态，分布必须为待出库2、出库中2、在途4、入库中2、待签收2、已签收4、已关闭8。
3. **出库/在途/入库/签收节点耗时计算** — 正确区分已完成节点实际耗时与未完成节点当前停留时长：出库=审批→出库完成，在途=出库完成→到仓，入库=到仓→验收完成，签收滞后=验收完成→签收；未完成节点统一以快照2026-04-15 18:00计算。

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

- 本地安装：`cp -r xpert-skills/7709037491400216374 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037491400216374/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
