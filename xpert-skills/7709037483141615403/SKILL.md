---
name: xpert-7709037483141615403
description: " 触发：核验补货约束条件、智能补货工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037483141615403"
  s2: "智能补货工作流"
  s3: "核验补货约束条件"
  experts: ["AGT-016"]
  source: xpert-answer-pack
---
# 核验补货约束条件

> 二级工作流「智能补货工作流」· 三级任务「核验补货约束条件」· tid `7709037483141615403` · 隶属专家 AGT-016 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **核验范围与七项约束口径** — 正确识别核验批次=40行候选补货行（SKU×仓×供应商，窗口2026-11-16~21、基准日2026-11-06），覆盖20个SKU、3仓、5供应商、7品类、14个供货组合；七项约束=MOQ、箱规取整、供应商周产能、仓库可用库位、效期覆盖…
2. **组内申请合计与核减系数计算** — 按组内申请口径计算四组合计：供应商×品类申请数量合计（14组合，总14,545件）、仓库申请体积合计（数量×单件体积，3仓总61.8499m³）、品类申请金额合计（数量×单价，7品类总1,526,662.00元）、供应商申请现金合计（金额×…
3. **效期覆盖判定与替代供应商建议** — 逐行计算覆盖天数=批次效期-到货日，判定5行不达标阻断：#24/#26/#27岭南喂养FEED批次效期2027-03-10覆盖111~114天<要求120天，#30/#32北方母婴SLEEP批次效期2027-02-10覆盖85~86天<要求…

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

- 本地安装：`cp -r xpert-skills/7709037483141615403 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037483141615403/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
