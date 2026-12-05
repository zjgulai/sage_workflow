---
name: xpert-7709037467600555812
description: "平台招商工作流是「平台生态」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖招商需求分析、商家筛选、准入审批、签约管理与供给质量治理的全周期运营。 触发：核验商家签约材料、平台招商工作流、招商运营专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037467600555812"
  s2: "平台招商工作流"
  s3: "核验商家签约材料"
  experts: ["AGT-024", "AGT-025"]
  source: xpert-answer-pack
---
# 核验商家签约材料

> 二级工作流「平台招商工作流」· 三级任务「核验商家签约材料」· tid `7709037467600555812` · 隶属专家 AGT-024, AGT-025 · 状态 ready

## 技能说明

平台招商工作流是「平台生态」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖招商需求分析、商家筛选、准入审批、签约管理与供给质量治理的全周期运营。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **五维逐项核验完整且口径正确** — 20家均须完成M1~M5判定，共100项；通过83项、未通过17项；不得以总分或抽样替代逐户逐维判定
2. **证照有效期复算正确** — 证照剩余天数须按计划签署日复算；最小10天、最大264天、均值130.05天；S-02为30天通过边界，S-05/S-08/S-20临期
3. **公章与授权核验正确** — S-06/S-08公章主体一致但模糊，S-09授权过期，S-20授权缺失；M2通过16家、未通过4家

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

- 本地安装：`cp -r xpert-skills/7709037467600555812 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037467600555812/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
