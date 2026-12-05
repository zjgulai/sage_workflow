---
name: xpert-7709037455094271787
description: "关键客户销售工作流是「海外销售/客户成功」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖大客户销售方案制定、报价商务条款、交付排期、合同签署与回款跟踪的全链路质量门禁。 触发：跟踪客户合同状态、关键客户销售工作流、客户成功经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037455094271787"
  s2: "关键客户销售工作流"
  s3: "跟踪客户合同状态"
  experts: ["AGT-025", "AGT-036"]
  source: xpert-answer-pack
---
# 跟踪客户合同状态

> 二级工作流「关键客户销售工作流」· 三级任务「跟踪客户合同状态」· tid `7709037455094271787` · 隶属专家 AGT-025, AGT-036 · 状态 ready

## 技能说明

关键客户销售工作流是「海外销售/客户成功」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖大客户销售方案制定、报价商务条款、交付排期、合同签署与回款跟踪的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **到期分桶与状态判定完整且口径正确** — 36份均须完成六桶分桶与跟踪状态判定；已到期6/30天内5/31-90天6/91-180天6/181-365天6/365天以上7，合计36；不得跳过待签署或用合同金额替代剩余天数
2. **跟踪状态五值判定正确** — 待签署6、履行中24、已到期·续约已签1、已到期·自动续约生效1、已到期·待处置4；已到期细分依次判定已签新约→自动续约生效→待处置
3. **四维风险评分与等级划分正确** — D1回款逾期/D2客诉履约/D3信用额度/D4到期续约各0-25，总分=四维之和；高≥70、中40-69、低<40；高10/中10/低16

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

- 本地安装：`cp -r xpert-skills/7709037455094271787 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037455094271787/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
