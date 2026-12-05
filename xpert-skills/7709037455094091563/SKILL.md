---
name: xpert-7709037455094091563
description: " 触发：生成商家成长任务、商家分层经营工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037455094091563"
  s2: "商家分层经营工作流"
  s3: "生成商家成长任务"
  experts: ["AGT-024", "AGT-021"]
  source: xpert-answer-pack
---
# 生成商家成长任务

> 二级工作流「商家分层经营工作流」· 三级任务「生成商家成长任务」· tid `7709037455094091563` · 隶属专家 AGT-024, AGT-021 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **规则口径与指标复算准确** — 严格依据GEN-01~08复算18家商家7项诊断指标（动销率/复购率/48h揽收率/直播占比保留1位小数%，CTR/CVR保留2位小数%，季均新品数整数款），并正确引用层级激励系数（S=1.5/A=1.2/B=1.0/C=0.8）与P0 1…
2. **缺口诊断与分层模板匹配准确** — 对照附件02「层级×类目」标杆算绝对缺口，按适用层级互斥（S层复购绑T08、A/B/C绑T04；S/A/B直播绑T06、C绑T09）匹配T01~T09；阶段1初选全池命中60项任务，名义预算¥194,800，预期GMV增量¥703,633
3. **动态SMART目标测算与上限封顶准确** — 按 目标=min(类目cap, 当前+max(绝对缺口×阶梯系数, 最小步长)) 计算全部任务SMART目标与截止日期，准确识别4项触及类目合理上限cap封顶的任务：M01-T03 CVR(5.80%)、M02-T03 CVR(5.90%)…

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

- 本地安装：`cp -r xpert-skills/7709037455094091563 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037455094091563/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
