---
name: xpert-7709037509585588010
description: "关键客户销售工作流是「海外销售/客户成功」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖大客户销售方案制定、报价商务条款、交付排期、合同签署与回款跟踪的全链路质量门禁。 触发：跟踪客户合同状态、关键客户销售工作流、客户成功经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037509585588010"
  s2: "关键客户销售工作流"
  s3: "跟踪客户合同状态"
  experts: ["AGT-025", "AGT-036"]
  source: xpert-answer-pack
---
# 跟踪客户合同状态

> 二级工作流「关键客户销售工作流」· 三级任务「跟踪客户合同状态」· tid `7709037509585588010` · 隶属专家 AGT-025, AGT-036 · 状态 ready

## 技能说明

关键客户销售工作流是「海外销售/客户成功」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖大客户销售方案制定、报价商务条款、交付排期、合同签署与回款跟踪的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **异常子集识别完整且口径正确** — 30份合同逐户核对三条异常线，16家命中异常子集（进行中信号/未决争议/逾期应收任一）；异常合同ID集合与三线并集完全一致
2. **到期分桶与状态判定正确** — 剩余天数=到期日-基准日；七档分布为已到期4/0-30天4/31-60天4/61-90天4/91-180天5/180天以上7/不适用2
3. **五维风险评分公式与上限正确** — 维度1=进行中交付逾期数×30+累计逾期天数×2；维度2=投诉×6+严重×12+销量缺口率×0.5+预警数×10；维度3=逾期天数×0.8+逾期余额/金额×80+票数×8；维度4=未决数×25+阶段分+min(金额占比,30)；维度5=分桶…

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

- 本地安装：`cp -r xpert-skills/7709037509585588010 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037509585588010/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
