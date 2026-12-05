---
name: xpert-7709037456608612159
description: " 触发：制定承运商整改计划、承运商管理工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037456608612159"
  s2: "承运商管理工作流"
  s3: "制定承运商整改计划"
  experts: ["AGT-019", "AGT-020"]
  source: xpert-answer-pack
---
# 制定承运商整改计划

> 二级工作流「承运商管理工作流」· 三级任务「制定承运商整改计划」· tid `7709037456608612159` · 隶属专家 AGT-019, AGT-020 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **考核范围与指标口径完整性** — 正确识别本次为2026-10常规月度考核整改，覆盖6家承运商×4项指标共24条考核记录；指标值=分子÷当月承运运单数保留6位小数；高优指标（准时率、签收影像回传率）≥阈值判达标、低优指标（破损率、遗失率）≤阈值判达标，恰压线按闭区间判达标；…
2. **不达标指标识别与恰压线判例** — 正确识别8条不达标记录：燕达速运准时率0.932927<0.95、顺捷物流破损率0.007568>0.005、恒信快运遗失率0.002762>0.002、瑞丰配送签收影像回传率0.971338<0.98、通达联运准时率0.931655与破损…
3. **承运商概览与当月扣罚测算** — 按6家承运商汇总月承运运单数、月结算金额、不达标指标数与对应整改事项数；按规则计提当月扣罚：单项不达标扣月结算金额1.0%、两项及以上不达标扣1.5%；燕达速运14,760.00元、顺捷物流12,950.00元、恒信快运10,500.00元…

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

- 本地安装：`cp -r xpert-skills/7709037456608612159 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037456608612159/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
