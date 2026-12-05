---
name: xpert-7709037467601473316
description: " 触发：核验商品订单状态、退换货与退款工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037467601473316"
  s2: "退换货与退款工作流"
  s3: "核验商品订单状态"
  experts: ["AGT-037", "AGT-020"]
  source: xpert-answer-pack
---
# 核验商品订单状态

> 二级工作流「退换货与退款工作流」· 三级任务「核验商品订单状态」· tid `7709037467601473316` · 隶属专家 AGT-037, AGT-020 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **核验范围与台账完整性** — 正确识别订单台账72笔、售后单台账36张及四渠道/三类型/十状态口径，逐单建立订单号-售后单号索引，无遗漏、无重复、无串项，期间边界2026-02-01~2026-04-01与基准日2026-04-05使用正确。
2. **订单状态回溯正确性** — 按订单时间戳链回推售后申请时点订单状态：未付款→待付款、付款未发货→待发货、发货未签收→已发货、签收未完成→已签收、完成→已完成、取消时间后→已取消，且与订单七态自洽判定一致。
3. **售后类型-状态兼容判定** — 按类型判定申请时订单状态兼容性：退货退款/换货仅允许已发货/已签收/已完成，已发货/已签收/已完成，已发货/已签收/已完成；仅退款另允许待发货；待付款/已取消一律不兼容。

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

- 本地安装：`cp -r xpert-skills/7709037467601473316 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037467601473316/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
