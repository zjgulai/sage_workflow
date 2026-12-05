---
name: xpert-7709037502481190710
description: "支付对账与差错工作流是“财务与资金”域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖支付渠道账单获取、完整性核验、与内部订单/流水的逐笔匹配、差异分类定位到差错处理与账务调整的全链路质量门禁。 触发：获取支付渠道账单、支付对账与差错工作流、结算会计"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037502481190710"
  s2: "支付对账与差错工作流"
  s3: "获取支付渠道账单"
  experts: ["AGT-040"]
  source: xpert-answer-pack
---
# 获取支付渠道账单

> 二级工作流「支付对账与差错工作流」· 三级任务「获取支付渠道账单」· tid `7709037502481190710` · 隶属专家 AGT-040 · 状态 ready

## 技能说明

支付对账与差错工作流是“财务与资金”域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖支付渠道账单获取、完整性核验、与内部订单/流水的逐笔匹配、差异分类定位到差错处理与账务调整的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **账单获取与完整性核验正确** — 64个应获取批次完整性核验全覆盖：已获取63批、未获取1批（DY-DYP-202611-W2），识别TM-WXP-202611-W3净额控制数不符（声明净额较明细合计多66.66元），阵地×通道批次连续性16组合×4周在册
2. **逐笔交易对账匹配正确** — 账单流水331行与内部订单/退款流水逐笔匹配350行全部完成：支付行按平台订单号匹配内部订单、退款行按平台订单号匹配内部退款流水，内部有记录而账单无对应行的记录单列19行（账单缺失侧）
3. **差异分类定位正确** — 交易层102笔差异按六类正确互斥分类：账单缺失19、内部订单缺失11、金额不一致29、费率错误21、重复入账5、跨期差异17，无差异248行；结算/文件层3类（批次未获取1、控制数不符1、到账差异4）分层单列，差异记录合计108条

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

- 本地安装：`cp -r xpert-skills/7709037502481190710 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037502481190710/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
