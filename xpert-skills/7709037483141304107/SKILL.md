---
name: xpert-7709037483141304107
description: "门店日常经营工作流是「门店运营」域下实体零售门店的日常经营监控工作流，覆盖客流统计、成交转化、会员渗透、异常预警与干预建议的周度闭环管理。 触发：监控门店客流转化、门店日常经营工作流、门店运营经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037483141304107"
  s2: "门店日常经营工作流"
  s3: "监控门店客流转化"
  experts: ["AGT-025", "AGT-021"]
  source: xpert-answer-pack
---
# 监控门店客流转化

> 二级工作流「门店日常经营工作流」· 三级任务「监控门店客流转化」· tid `7709037483141304107` · 隶属专家 AGT-025, AGT-021 · 状态 ready

## 技能说明

门店日常经营工作流是「门店运营」域下实体零售门店的日常经营监控工作流，覆盖客流统计、成交转化、会员渗透、异常预警与干预建议的周度闭环管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **指标口径核算完整且有效值正确** — 12家门店须完成客流/成交单数/成交金额/会员单数/会员金额5项原始合计与有效值，以及转化率、客单价、会员渗透率；有效值=原始周合计+已闭环缺陷调整
2. **数据质量缺陷识别与处理正确** — 7条缺陷须逐条机检并说明处理方式；已闭环6条调整计入有效指标，待复核1条（S12会员金额）不调整并触发N6
3. **环比同比变化率核算正确** — 每店须计算环比客流/成交/金额变化率、同比客流/成交/金额变化率及转化率环比相对变化率，基于缺陷处理后有效指标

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

- 本地安装：`cp -r xpert-skills/7709037483141304107 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037483141304107/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
