---
name: xpert-7709037536354537259
description: "搜索与站内流量运营工作流是「流量运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖关键词目标设定、排名监测、搜索词分析、否定词与收割词管理、流量结构优化的全链路运营管理。 触发：监控关键词排名、搜索与站内流量运营工作流、SEO运营专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037536354537259"
  s2: "搜索与站内流量运营工作流"
  s3: "监控关键词排名"
  experts: ["AGT-022", "AGT-032"]
  source: xpert-answer-pack
---
# 监控关键词排名

> 二级工作流「搜索与站内流量运营工作流」· 三级任务「监控关键词排名」· tid `7709037536354537259` · 隶属专家 AGT-022, AGT-032 · 状态 ready

## 技能说明

搜索与站内流量运营工作流是「流量运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖关键词目标设定、排名监测、搜索词分析、否定词与收割词管理、流量结构优化的全链路运营管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **排名监测数据完整性与口径正确** — 20词×4周=80个观测点全部纳入；周窗口W-3~W0首尾日计入，报告基准日2026-12-14；排名为自然名次越小越靠前
2. **目标带/跌幅/趋势分级判定正确** — 目标带达标6词/失守14词；跌幅分级大幅7/下跌9/平稳3/上升1；趋势下行13/平稳6/上行1；判据为当前排名≤上限、近周跌幅=W0−W-1、累计=W0−W-3
3. **豁免规则执行正确** — E1品牌词3词豁免竞争判定；E2新品宽限3词（KW-12上线56天边界、KW-14 49天、KW-15 35天）；E3算法豁免17词（|跌幅|≤10名，其中10词实际降级）；KW-13上线63天不适用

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

- 本地安装：`cp -r xpert-skills/7709037536354537259 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037536354537259/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
