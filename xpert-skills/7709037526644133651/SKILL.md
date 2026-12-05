---
name: xpert-7709037526644133651
description: "门店日常经营工作流是「门店运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖门店商品可售率监控、销售目标达成、运营任务调整、经营异常识别与整改的全周期经营管理。 触发：分析门店销售目标、门店日常经营工作流、门店运营经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037526644133651"
  s2: "门店日常经营工作流"
  s3: "分析门店销售目标"
  experts: ["AGT-025", "AGT-021"]
  source: xpert-answer-pack
---
# 分析门店销售目标

> 二级工作流「门店日常经营工作流」· 三级任务「分析门店销售目标」· tid `7709037526644133651` · 隶属专家 AGT-025, AGT-021 · 状态 ready

## 技能说明

门店日常经营工作流是「门店运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖门店商品可售率监控、销售目标达成、运营任务调整、经营异常识别与整改的全周期经营管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **三因子口径核算完整且修正正确** — 12家均须完成目标销售额推导、转化率/客单价推导与三因子核算销售额核对；4条缺陷按字段与门店正确应用修正值，销售额不修正
2. **数据质量缺陷识别与处理正确** — 4条缺陷（S04/S09/S10客流量、S11成交单数）须逐条匹配门店与字段，修正方向与差异正确，未标记8家按原值
3. **达成率分级判定正确** — 12家逐店判定达成率并分级；优秀3、达标3、预警3、严重未达标3，四级互斥合计12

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

- 本地安装：`cp -r xpert-skills/7709037526644133651 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037526644133651/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
