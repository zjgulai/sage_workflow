---
name: xpert-7709037484982767414
description: "库存分配与调拨工作流是「需求计划、库存与补货」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖渠道库存需求测算、仓组供需平衡与分配优先级执行的全链路质量门禁。 触发：计算渠道库存需求、库存分配与调拨工作流、库存计划师"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037484982767414"
  s2: "库存分配与调拨工作流"
  s3: "计算渠道库存需求"
  experts: ["AGT-017", "AGT-020"]
  source: xpert-answer-pack
---
# 计算渠道库存需求

> 二级工作流「库存分配与调拨工作流」· 三级任务「计算渠道库存需求」· tid `7709037484982767414` · 隶属专家 AGT-017, AGT-020 · 状态 ready

## 技能说明

库存分配与调拨工作流是「需求计划、库存与补货」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖渠道库存需求测算、仓组供需平衡与分配优先级执行的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **规划窗口与输入隔离** — 正确锁定2026-12-07至2026-12-16共10天；区分渠道库存、渠道在途、仓组池供给、确认在途、逾期确认在途与未确认在途
2. **有效需求与目标库存计算** — 逐行按基准日需求×(1+需求增幅)计算有效日需求，并按ROUND(有效日需求×目标覆盖天数,0)得到目标库存
3. **渠道有效库存与目标缺口** — 按渠道现货+渠道确认在途计算渠道有效库存，并按MAX(目标库存-渠道有效库存,0)计算缺口和金额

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

- 本地安装：`cp -r xpert-skills/7709037484982767414 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037484982767414/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
