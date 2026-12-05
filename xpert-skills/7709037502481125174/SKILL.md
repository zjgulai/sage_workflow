---
name: xpert-7709037502481125174
description: "本地补贴与活动工作流是「促销与活动运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖各市场平台补贴计划的规则设计、对象筛选、预算分配、审批执行与效果评估的全生命周期管理。 触发：设计本地补贴规则、本地补贴与活动工作流、补贴策略专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037502481125174"
  s2: "本地补贴与活动工作流"
  s3: "设计本地补贴规则"
  experts: ["AGT-026", "AGT-035"]
  source: xpert-answer-pack
---
# 设计本地补贴规则

> 二级工作流「本地补贴与活动工作流」· 三级任务「设计本地补贴规则」· tid `7709037502481125174` · 隶属专家 AGT-026, AGT-035 · 状态 ready

## 技能说明

本地补贴与活动工作流是「促销与活动运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖各市场平台补贴计划的规则设计、对象筛选、预算分配、审批执行与效果评估的全生命周期管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **补贴规则体系与双券互斥防套利完整度** — 输出编号化CN-LB-01~14规则条目，完整覆盖纯CNY口径、育儿国补15%与同城消费券10%互斥（MX-01~06）、阶梯满减（T1满299减30/T2满599减70/T3满999减130）、毛利、封顶、68%控价地板、效期/库龄/库存…
2. **经济口径与多重单件封顶（含大件8%/¥120）准确** — 贡献毛利=零售价×(1-12.0%)-采购成本-履约费，准入门槛贡献毛利率≥32.0%（CN-F-01）；单件补贴上限=min(贡献毛利-零售价×18.0%, 大件≥3.0kg限8.0%, ¥120.00)；识别大件CS-200(¥79.9…
3. **四闸门准入与特殊边界陷阱判定（效期/退货/新品/医疗）** — 精确命中5个关键边界案例：①拦截高毛利53.19%/ROI 1.95但效期敏感仅剩4个月(<6月)的BS-200（CN-F-09）；②MB-300上期ROI=1.20踩线通过入B级；③SW-60退货率6.8%(>6.0%)从A级降入B级；④…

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

- 本地安装：`cp -r xpert-skills/7709037502481125174 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037502481125174/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
