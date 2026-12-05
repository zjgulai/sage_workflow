---
name: xpert-7709037502481567542
description: " 触发：提交补货订单审批、智能补货工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037502481567542"
  s2: "智能补货工作流"
  s3: "提交补货订单审批"
  experts: ["AGT-016"]
  source: xpert-answer-pack
---
# 提交补货订单审批

> 二级工作流「智能补货工作流」· 三级任务「提交补货订单审批」· tid `7709037502481567542` · 隶属专家 AGT-016 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **订单批次范围与明细台账完整性** — 正确识别批次APR-2026W48共28行已确认补货订单、审批基准日2026-11-20，覆盖16个SKU、3个收货仓、7家供应商、4个预算科目与26项依据附件；逐条使用订单行号、SKU、供应商、数量、单价、登记金额、交期、收货仓、依据附件…
2. **8项完整性核验与缺失判定** — 按8项字段逐行核验：供应商编码、采购数量、单价、登记金额、要求交期、收货仓编码、依据附件编号、预算科目编码全部非空，且供应商/收货仓/预算科目/依据附件编码在附件04主数据登记有效；任一项缺失或无效即判「缺失」转缺失材料清单，不进入审批路由…
3. **应付金额复算与金额勾稽** — 逐行复算应付金额=采购数量×单价（ROUND_HALF_UP保留2位），金额勾稽差=登记金额-应付金额；全部28行勾稽差必须=0.00元；采购数量或单价缺失的订单应付金额无法核验按0.00列示并在缺失清单说明。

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

- 本地安装：`cp -r xpert-skills/7709037502481567542 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037502481567542/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
