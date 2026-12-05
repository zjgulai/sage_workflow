---
name: xpert-7709037487876509503
description: " 触发：优化履约网络布局、履约网络规划工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037487876509503"
  s2: "履约网络规划工作流"
  s3: "优化履约网络布局"
  experts: ["AGT-020", "AGT-016"]
  source: xpert-answer-pack
---
# 优化履约网络布局

> 二级工作流「履约网络规划工作流」· 三级任务「优化履约网络布局」· tid `7709037487876509503` · 隶属专家 AGT-020, AGT-016 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **基线范围与8仓索引完整性** — 正确识别本题是现有8仓存量整合，建立8个仓库、34条区域需求线路、272条候选路由、541850单基线月订单量和1880000标准件库存的完整索引；逐仓订单量与线路合计闭合，无遗漏、无重复、无新增仓。
2. **利用率、覆盖重叠与成本倒挂诊断** — 逐仓实算利用率、固定成本/单、全成本/单和成本倒挂倍数：WH03利用率36.000000%、重叠率76.000000%、成本1.451375倍；WH05利用率45.000000%、重叠率82.000000%、成本1.264286倍；WH07…
3. **关停并转决策与存量减量边界** — 严格按规则输出关停2仓、转型1仓、保留5仓：关停WH03/WH05，转型WH07，保留WH01/WH02/WH04/WH06/WH08，其中WH01/WH02/WH04为承接仓；动作计数2+1+5=8闭合。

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

- 本地安装：`cp -r xpert-skills/7709037487876509503 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037487876509503/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
