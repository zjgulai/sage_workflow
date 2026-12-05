---
name: xpert-7709037479512690474
description: " 触发：生成支付调账建议、支付对账与差错工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037479512690474"
  s2: "支付对账与差错工作流"
  s3: "生成支付调账建议"
  experts: ["AGT-040"]
  source: xpert-answer-pack
---
# 生成支付调账建议

> 二级工作流「支付对账与差错工作流」· 三级任务「生成支付调账建议」· tid `7709037479512690474` · 隶属专家 AGT-040 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **差错池完整性、调账口径与场景区隔** — 正确识别调账窗口2026-11-01至2026-11-15共15天、调账基准日2026-11-30、5个支付通道、7类复杂支付机制（合并支付/分期支付/平台补贴/跨店满减分摊/预售定金尾款/秒杀重复扣款/峰值退款积压）、15类差异成因，差错…
2. **差异核定与待调金额复算** — 逐条复算差异核定金额=应确认-已入账（补贴应到-实收+通道手续费差+退款差+券分摊差）与待调金额=差异核定-已入账差异，全部按ROUND_HALF_UP保留2位小数，差异核定合计102,559.40元、待调合计101,498.24元、待调绝…
3. **五类处理路径判定** — 按规则逐条判定五类路径：重复扣款（DUP1/DUP2）→需冲回重复收入；退款处理中（RFP）或证据待补充→需挂账观望；手续费差异（FEE1/FEE2）→需追补通道手续费；平台确认类（SUBW/SUBP/XPD/TLP/RFW）→需平台结算确…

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

- 本地安装：`cp -r xpert-skills/7709037479512690474 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037479512690474/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
