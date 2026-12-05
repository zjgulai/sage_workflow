---
name: xpert-7709037470617308969
description: " 触发：评估广告增量回报、效果广告投放工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037470617308969"
  s2: "效果广告投放工作流"
  s3: "评估广告增量回报"
  experts: ["AGT-032"]
  source: xpert-answer-pack
---
# 评估广告增量回报

> 二级工作流「效果广告投放工作流」· 三级任务「评估广告增量回报」· tid `7709037470617308969` · 隶属专家 AGT-032 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **实验有效性与污染剔除正确** — 识别20对城市、剔除P07后有效19对；说明P07深圳对照城市平台城市券污染；有效配对平行趋势最大漂移3.72%≤4pp
2. **逐配对DiD与增量收入计算正确** — 使用pair_expected_post=treat_pre×(control_post/control_pre)并逐对求和；预期实验组测试期成交10,436,223CNY、增量收入527,223CNY、加权提升率5.05%
3. **增量ROAS与花费口径正确** — 有效配对广告花费342,551CNY；增量ROAS=527,223/342,551=1.54；P07花费不进入可放量iROAS口径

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

- 本地安装：`cp -r xpert-skills/7709037470617308969 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037470617308969/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
