---
name: xpert-7709037514233401129
description: "本地补贴与活动工作流是「促销与活动运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖各市场平台补贴计划的规则设计、对象筛选、预算分配、审批执行与效果评估的全生命周期管理。 触发：筛选本地补贴对象、本地补贴与活动工作流、补贴策略专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037514233401129"
  s2: "本地补贴与活动工作流"
  s3: "筛选本地补贴对象"
  experts: ["AGT-026", "AGT-035"]
  source: xpert-answer-pack
---
# 筛选本地补贴对象

> 二级工作流「本地补贴与活动工作流」· 三级任务「筛选本地补贴对象」· tid `7709037514233401129` · 隶属专家 AGT-026, AGT-035 · 状态 ready

## 技能说明

本地补贴与活动工作流是「促销与活动运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖各市场平台补贴计划的规则设计、对象筛选、预算分配、审批执行与效果评估的全生命周期管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **筛选工作流与多级规则执行完整** — 严格按SEL-01（SKU四门槛）→SEL-02（效期剩余月数）→SEL-03（前15天防破价/真降幅/25%净毛利）→SEL-04（14天有效覆盖/仓店履约率）→SEL-05（渠道内净毛利率降序截断与备选池）顺序执行，基准日2026-10…
2. **SEL-01 SKU级准入淘汰判定准确** — 准确识别10个通过SKU（41单元）与2个淘汰SKU（7单元）：SW-03（ROI 0.92<1.20、核销68%<75%、退货9.4%>8.0%、淘汰/清仓且老化风险）淘汰U-08/U-23/U-31；MP-60（基础毛利率42.31%<…
3. **SEL-02效期剩余月数与多批次隔离判定准确** — 正确按ROUND((到期日-2026-10-15)/30,1)计算剩余月数并剔除不达标批次：U-15 BL-200@CH-JD剩11.8月<12.0月（可用0件被拦）；U-42 BS-300@CD-S01剔除B-CD-01A 180件(8.…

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

- 本地安装：`cp -r xpert-skills/7709037514233401129 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037514233401129/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
