---
name: xpert-7709037488291417910
description: "本地补贴与活动工作流是「促销与活动运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖各市场平台补贴计划的规则设计、对象筛选、预算分配、审批执行与效果评估的全生命周期管理。 触发：监控补贴预算消耗、本地补贴与活动工作流、补贴策略专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037488291417910"
  s2: "本地补贴与活动工作流"
  s3: "监控补贴预算消耗"
  experts: ["AGT-026", "AGT-035"]
  source: xpert-answer-pack
---
# 监控补贴预算消耗

> 二级工作流「本地补贴与活动工作流」· 三级任务「监控补贴预算消耗」· tid `7709037488291417910` · 隶属专家 AGT-026, AGT-035 · 状态 ready

## 技能说明

本地补贴与活动工作流是「促销与活动运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖各市场平台补贴计划的规则设计、对象筛选、预算分配、审批执行与效果评估的全生命周期管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **多币种逐日折算与基础监控口径执行完整（MON-01~04）** — 严格执行主币种USD、统一汇率锚点（USD/CNY=7.10、EUR/CNY=7.80、MXN/CNY=0.41）及MON-02先逐日ROUND(...,2)折USD后加总；正确计算消耗率=累计实付/预算、计划进度=D01-D10计划/预算…
2. **六市场核心监控与Run-Rate指标准确** — 准确算出6市场累计实付、消耗率、预算余额、预计全程结算及预计/预算比：MKT-DE $34,407.89/107.52%/-$2,407.89/$48,171.05/150.53%；MKT-UK $21,600.00/90.00%/$2,4…
3. **五级互斥预警状态判定准确性（MON-05）** — 严格按MON-05互斥优先级（超支>红色>110%>黄色(103%,110%]>正常[90%,103%]>消化不足<90%）完成6市场定档：超支预警1个（MKT-DE）、红色预警1个（MKT-UK）、黄色预警1个（MKT-SH）、正常1个（…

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

- 本地安装：`cp -r xpert-skills/7709037488291417910 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037488291417910/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
