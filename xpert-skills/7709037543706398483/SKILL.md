---
name: xpert-7709037543706398483
description: "商品安全事件与召回工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖安全事件核验、召回分级、范围界定、成本估算、审批提交与监管通报的全链路管理。 触发：提交商品召回审批、商品安全事件与召回工作流、质量法规专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037543706398483"
  s2: "商品安全事件与召回工作流"
  s3: "提交商品召回审批"
  experts: ["AGT-018", "AGT-044"]
  source: xpert-answer-pack
---
# 提交商品召回审批

> 二级工作流「商品安全事件与召回工作流」· 三级任务「提交商品召回审批」· tid `7709037543706398483` · 隶属专家 AGT-018, AGT-044 · 状态 ready

## 技能说明

商品安全事件与召回工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖安全事件核验、召回分级、范围界定、成本估算、审批提交与监管通报的全链路管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **境外召回触发事实识别** — 明确CPSC Release 25-386于2025-11-20发布，海外范围为MB128-2502UA/2503UB合计5,000件，缺陷为高功率小磁体因焊缝开裂可触及，海外11起事件含2起误吞伤害
2. **批次比对方法正确** — 沿磁体原料批→封装磁性部件批→整机批→市场的批次树比较，不以SKU名或同产品平台本身直接扩大/缩小范围；识别MG-2502E/MG-2503A与L2异常工艺窗为范围锚点
3. **国内召回范围正确** — 纳入MB128-2502CN1（3,600件）与MB128-2503CN1（2,800件）合计6,400件；排除MB128-2503CN2、MB128-2501CN1，MB128-2504CN1排除但观察90日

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

- 本地安装：`cp -r xpert-skills/7709037543706398483 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037543706398483/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
