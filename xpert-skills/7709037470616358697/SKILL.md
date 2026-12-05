---
name: xpert-7709037470616358697
description: "采购订单管理工作流是「采购与供应链」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖采购需求确认、订单创建、审批提交、供应商确认、到货跟踪与订单关闭的全生命周期管理。 触发：核验采购订单参数、采购订单管理工作流、采购专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037470616358697"
  s2: "采购订单管理工作流"
  s3: "核验采购订单参数"
  experts: ["AGT-015"]
  source: xpert-answer-pack
---
# 核验采购订单参数

> 二级工作流「采购订单管理工作流」· 三级任务「核验采购订单参数」· tid `7709037470616358697` · 隶属专家 AGT-015 · 状态 ready

## 技能说明

采购订单管理工作流是「采购与供应链」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖采购需求确认、订单创建、审批提交、供应商确认、到货跟踪与订单关闭的全生命周期管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **PO参数完整性核验完整且逐字段可追溯** — 完整覆盖SKU、数量、单价、币种、税率、要求交期、收货地址7项；完整13行、异常8行、缺项9个、严重缺项1行
2. **申请单与订单追溯逻辑正确** — 正确识别无映射、SKU不一致、未批准、单行超申请、累计超耗、交期晚于需求日；追溯异常8个、影响8行
3. **协议价与MOQ校验专业准确** — 核验协议有效期、启用标记、协议币种、协议税率、跨币种折算单价和MOQ；协议异常14个、影响11行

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

- 本地安装：`cp -r xpert-skills/7709037470616358697 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037470616358697/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
