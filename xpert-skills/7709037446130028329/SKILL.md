---
name: xpert-7709037446130028329
description: "商品安全事件与召回工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖安全事件核验、召回分级、范围界定、成本估算、审批提交与监管通报的全链路管理。 触发：提交商品召回审批、商品安全事件与召回工作流、质量法规专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037446130028329"
  s2: "商品安全事件与召回工作流"
  s3: "提交商品召回审批"
  experts: ["AGT-018", "AGT-044"]
  source: xpert-answer-pack
---
# 提交商品召回审批

> 二级工作流「商品安全事件与召回工作流」· 三级任务「提交商品召回审批」· tid `7709037446130028329` · 隶属专家 AGT-018, AGT-044 · 状态 ready

## 技能说明

商品安全事件与召回工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖安全事件核验、召回分级、范围界定、成本估算、审批提交与监管通报的全链路管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **主动召回定性正确** — 明确本题是企业检测主动发现并主动决策的召回；未收到监管责令，也不是海外召回联动；审批对象包括主动启动确认、范围、预算、渠道执行和供应商追偿授权；缺陷确认后不得继续销售
2. **标准与超标证据完整** — 引用GB 38995-2020、GB 4806.7-2023限值0.050mg/kg和PC婴幼儿禁用要求、GB 31604.10-2016检测方法；列明受影响3批内部均值0.068/0.081/0.089mg/kg且9/9复测超标，外部复核…
3. **风险评估推导链正确** — 按危害×暴露×概率推导：S=3（BPA内分泌干扰+婴幼儿脆弱人群+慢性潜在风险但无严重急性伤害）、E=4（20,600只受影响/13,910只已售/全国5渠道/每日重复使用）、P=3（多批次多复测确认超标但伤害表现未确认）；S×E×P=36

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

- 本地安装：`cp -r xpert-skills/7709037446130028329 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037446130028329/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
