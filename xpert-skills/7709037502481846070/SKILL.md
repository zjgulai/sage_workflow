---
name: xpert-7709037502481846070
description: "跟踪合同审批状态：按审批规则判定层级、节点计时、超时升级分级，输出审批状态总表、超时督办清单、节点瓶颈分析与金额敞口。 触发：跟踪合同审批状态、商业合同与争议工作流、法务合同管理专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037502481846070"
  s2: "商业合同与争议工作流"
  s3: "跟踪合同审批状态"
  experts: ["AGT-043"]
  source: xpert-answer-pack
---
# 跟踪合同审批状态

> 二级工作流「商业合同与争议工作流」· 三级任务「跟踪合同审批状态」· tid `7709037502481846070` · 隶属专家 AGT-043 · 状态 ready

## 技能说明

跟踪合同审批状态：按审批规则判定层级、节点计时、超时升级分级，输出审批状态总表、超时督办清单、节点瓶颈分析与金额敞口。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **汇率折算与AP-01审批层级判定** — 20份合同均先按CNY=1.00、USD/CNY=7.10、EUR/CNY=7.80逐单ROUND至分折算CNY（全台账合计¥7,247,800.00），再按<=10万T1、(10万,50万]T2、(50万,150万]T3、>150万T4判…
2. **AP-02自然日计时与特殊状态分离** — 严格区分台账状态：审批中16份（¥6,765,800.00）、退回待补件2份（CT-2026-005/014，¥250,000.00）、已终审待用印2份（CT-2026-013/020，¥232,000.00）；审批中16份按基准日2026…
3. **AP-03节点超时判定与三级升级分级** — 审批中16份中超时11份（超时率68.75%/68.8%，¥5,383,400.00）、正常5份（¥1,382,400.00）；按左开右闭区间准确分出L3督办4份（001/002/006/011，¥1,972,000.00）、L2升级3份（…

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

- 本地安装：`cp -r xpert-skills/7709037502481846070 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037502481846070/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
