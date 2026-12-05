---
name: xpert-7709037467471286052
description: " 触发：生成支付调账建议、支付对账与差错工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037467471286052"
  s2: "支付对账与差错工作流"
  s3: "生成支付调账建议"
  experts: ["AGT-040"]
  source: xpert-answer-pack
---
# 生成支付调账建议

> 二级工作流「支付对账与差错工作流」· 三级任务「生成支付调账建议」· tid `7709037467471286052` · 隶属专家 AGT-040 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **支付对账核算范围与差异明细台账完整性** — 正确识别本核算期2026-10-01至2026-10-31常规月结口径、5类支付通道（支付宝/微信支付/银联/京东支付/抖音支付）、9类差异，差异明细记录共104条，逐条使用差异编号、通道、类型、方向、渠道口径金额、内部口径金额、差异金额、…
2. **差异类型分类与口径金额执行** — 正确执行9类差异分类：手续费差异FEE、退款未同步REFUND_NOSYNC、跨期结算CROSS_PERIOD、支付成功订单取消PAY_CANCEL、部分退款PART_REFUND、账单缺失BILL_MISSING、内部重复入账DUP_EN…
3. **处理路径判定与分级处置** — 按处理路径分类：证据不足→不可调账升级、金额无法确认→不可调账升级、内部重复入账→冲回、金额待确认→暂估、其余→可调账；判定优先级为证据/金额状态先于类型，同一记录只归入一条路径。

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

- 本地安装：`cp -r xpert-skills/7709037467471286052 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037467471286052/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
