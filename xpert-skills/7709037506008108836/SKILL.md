---
name: xpert-7709037506008108836
description: "推荐搜索算法运营工作流是「平台与算法运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖推荐策略参数配置、召回与排序调优、流量分布分析、模型训练评估与效果监控的全流程算法运营管理。 触发：配置推荐策略参数、推荐搜索算法运营工作流、推荐算法运营"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037506008108836"
  s2: "推荐搜索算法运营工作流"
  s3: "配置推荐策略参数"
  experts: ["AGT-024", "AGT-049"]
  source: xpert-answer-pack
---
# 配置推荐策略参数

> 二级工作流「推荐搜索算法运营工作流」· 三级任务「配置推荐策略参数」· tid `7709037506008108836` · 隶属专家 AGT-024, AGT-049 · 状态 ready

## 技能说明

推荐搜索算法运营工作流是「平台与算法运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖推荐策略参数配置、召回与排序调优、流量分布分析、模型训练评估与效果监控的全流程算法运营管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **口径与范围正确** — 以附件02 EXP-01~08为准：5场景×6参数=30项全覆盖；参数范围按EXP-02；分层提权按EXP-03；探索位分配按EXP-04；联动按EXP-05；审批按EXP-06（|相对变动|>20%）；熔断按EXP-07；指令按附件04 …
2. **新参数取值正确** — explore_quota：0.08/0.05/0.08/0.04/0.06；new_boost_base：1.50/1.40/1.45/1.30/1.45；explore_days全场景21（详情页维持）；fresh_window全场景4…
3. **分层提权计算正确** — 最终提权=min(new_boost_base×tier_coef,2.0)：首页1.8750/1.5000/1.2000、搜索1.7500/1.4000/1.1200、详情页1.8125/1.4500/1.1600、购物车1.6250/1…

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

- 本地安装：`cp -r xpert-skills/7709037506008108836 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037506008108836/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
