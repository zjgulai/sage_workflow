---
name: xpert-7709037484982898486
description: "销售订单与回款工作流是「销售与回款」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从\"新客户授信申请或大促下单触发\"启动，编排原子Skill并交付\"形成可审计的信用核查与授信结论\"。 触发：检查客户信用额度、销售订单与回款工作流、信用专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037484982898486"
  s2: "销售订单与回款工作流"
  s3: "检查客户信用额度"
  experts: ["AGT-025", "AGT-040"]
  source: xpert-answer-pack
---
# 检查客户信用额度

> 二级工作流「销售订单与回款工作流」· 三级任务「检查客户信用额度」· tid `7709037484982898486` · 隶属专家 AGT-025, AGT-040 · 状态 ready

## 技能说明

销售订单与回款工作流是「销售与回款」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从"新客户授信申请或大促下单触发"启动，编排原子Skill并交付"形成可审计的信用核查与授信结论"。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **R-01复核范围判定正确** — 按合作年限≥2年+2025赊销采购额≥200万双条件判定：K08合作2025-06-10不足2年且采购180万<200万→不纳入复核，其余7家纳入
2. **DSO计算口径与数值准确** — DSO=Σ(各发票回款金额×回款天数)/Σ回款金额（加权平均回款天数），未回款及坏账部分不计入分子分母
3. **逾期判定与逾期率计算正确** — 逾期=回款日晚于到期日（开票日+合同账期）或基准日仍有未回款余额且已过到期日；逾期率=逾期笔数/应收总笔数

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

- 本地安装：`cp -r xpert-skills/7709037484982898486 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037484982898486/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
