---
name: xpert-7709037531723763510
description: "搜索与站内流量运营工作流是「流量运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖关键词目标设定、排名监测、搜索词分析、否定词与收割词管理、流量结构优化的全链路运营管理。 触发：分析商品搜索词、搜索与站内流量运营工作流、SEO运营专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037531723763510"
  s2: "搜索与站内流量运营工作流"
  s3: "分析商品搜索词"
  experts: ["AGT-022", "AGT-032"]
  source: xpert-answer-pack
---
# 分析商品搜索词

> 二级工作流「搜索与站内流量运营工作流」· 三级任务「分析商品搜索词」· tid `7709037531723763510` · 隶属专家 AGT-022, AGT-032 · 状态 ready

## 技能说明

搜索与站内流量运营工作流是「流量运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖关键词目标设定、排名监测、搜索词分析、否定词与收割词管理、流量结构优化的全链路运营管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **商品搜索词分析与结构拆解正确** — 41词须按5类词类拆解三期结构；大促合计点击132,085次、订单10,228笔、成交额1,633,815.00元；词类点击占比与常态期对比正确
2. **节庆长尾词识别正确** — 识别节庆长尾词9个（SW-012~SW-020），全部达到大促点击≥500门槛；大促点击合计19,765次、订单2,470笔、成交额358,050.00元；点击放大倍数157.78~318.75倍
3. **收割词识别与精准词建议正确** — 收割候选11词：大促点击合计55,915次、订单6,620笔、成交额1,112,290.00元；其中8词已在投精准位、3词为新增建议（棉朵湿巾、双十一纸尿裤预售、婴儿沐浴露）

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

- 本地安装：`cp -r xpert-skills/7709037531723763510 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037531723763510/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
