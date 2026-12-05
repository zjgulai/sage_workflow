---
name: xpert-7709037519274250020
description: " 触发：提交客户退款审批、退换货与退款工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037519274250020"
  s2: "退换货与退款工作流"
  s3: "提交客户退款审批"
  experts: ["AGT-037", "AGT-020"]
  source: xpert-answer-pack
---
# 提交客户退款审批

> 二级工作流「退换货与退款工作流」· 三级任务「提交客户退款审批」· tid `7709037519274250020` · 隶属专家 AGT-037, AGT-020 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **审批范围与申请明细台账完整性** — 正确识别本批次为2026-11-01至2026-11-30共30天受理的132笔退款申请，覆盖5个渠道、5种申请类型、10类原因码、130笔关联订单；逐笔使用申请单号、申请日期、客户编号、渠道、订单号、申请类型、原因码、申请退款金额、退货状…
2. **前置校验顺序与不予受理判定** — 正确执行BJ-01金额无效→BJ-02超实付→BJ-03重复申请→BJ-04状态不符→BJ-05超时效的固定顺序，先命中先判；不予受理共17笔：BJ-04×6、BJ-05×6、BJ-02×2、BJ-03×2、BJ-01×1，且不再进入凭证核…
3. **订单状态与分原因码售后时效核验** — 按原因码核对订单状态与签收时效：退货退款/质量问题退款/换货退差价类须订单已签收或已完成，WX未发货取消须订单未签收；时效按签收日至申请日自然日，Q7≤7天、SH/FH/PH/QT≤15天、ZLQ≤90天、YJ/BF/HB≤30天、WX不限…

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

- 本地安装：`cp -r xpert-skills/7709037519274250020 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037519274250020/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
