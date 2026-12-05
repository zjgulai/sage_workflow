---
name: xpert-7709037434089541418
description: "平台招商工作流是「平台生态」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖招商需求分析、商家筛选、准入审批、签约管理与供给质量治理的全周期运营。 触发：筛选目标商家名单、平台招商工作流、招商运营专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037434089541418"
  s2: "平台招商工作流"
  s3: "筛选目标商家名单"
  experts: ["AGT-024", "AGT-025"]
  source: xpert-answer-pack
---
# 筛选目标商家名单

> 二级工作流「平台招商工作流」· 三级任务「筛选目标商家名单」· tid `7709037434089541418` · 隶属专家 AGT-024, AGT-025 · 状态 ready

## 技能说明

平台招商工作流是「平台生态」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖招商需求分析、商家筛选、准入审批、签约管理与供给质量治理的全周期运营。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **一票否决规则执行正确** — 3家确证否决商家全部淘汰：NB-05售假前科、SK-05资质造假、FD-05黑名单关联；否决优先于总分，高分不得豁免
2. **五维加权评分计算正确** — 30家候选均按品牌力25%+供给能力25%+价格力20%+服务能力20%+配合度10%计算，总分保留2位；候选平均分84.83分
3. **类目名额分配正确** — 12个目标席位按供给缺口占比分配为纸尿裤/拉拉裤3、奶粉/辅食2、喂养用品2、洗护护肤2、玩具/早教2、孕产/出行1，合计12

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

- 本地安装：`cp -r xpert-skills/7709037434089541418 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037434089541418/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
