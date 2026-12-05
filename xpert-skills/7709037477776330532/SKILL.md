---
name: xpert-7709037477776330532
description: "本地补贴与活动工作流是「促销与活动运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖各市场平台补贴计划的规则设计、对象筛选、预算分配、审批执行与效果评估的全生命周期管理。 触发：评估补贴增量订单、本地补贴与活动工作流、补贴策略专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037477776330532"
  s2: "本地补贴与活动工作流"
  s3: "评估补贴增量订单"
  experts: ["AGT-026", "AGT-035"]
  source: xpert-answer-pack
---
# 评估补贴增量订单

> 二级工作流「本地补贴与活动工作流」· 三级任务「评估补贴增量订单」· tid `7709037477776330532` · 隶属专家 AGT-026, AGT-035 · 状态 ready

## 技能说明

本地补贴与活动工作流是「促销与活动运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖各市场平台补贴计划的规则设计、对象筛选、预算分配、审批执行与效果评估的全生命周期管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **评估范围、去噪与多币种汇率折算正确** — 覆盖9市场×10SKU=90单元；剔除352单未付款噪声单，采用有效支付订单9,876单（4,287券单+5,589自然单）；剔除平台分担$2,342.11，以品牌实付补贴$17,765.85（¥126,137.54）作为ROI分母；EUR…
2. **28天DID基线预期与有效天数应用正确** — 严格采纳附件04有效补贴天数（TT-UK=21天、SEA-P01=21天、其余7市场=28天）及附件02对照组趋势系数k_m（0.96~1.12），算得90单元DID预期订单7,575.38单与毛DID增量+2,300.62单
3. **毛/净/有效三口径瀑布增量与ROI计算准确** — 完成三层瀑布递进：毛增量+2,300.62单（毛利+$30,641.43、毛ROI=1.72）→扣超额退货198.42单得净增量+2,102.20单（净利+$26,756.19、净ROI=1.51）→扣24簇245单跨站套利得有效净增量+1…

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

- 本地安装：`cp -r xpert-skills/7709037477776330532 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037477776330532/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
