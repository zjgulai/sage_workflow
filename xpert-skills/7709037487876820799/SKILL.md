---
name: xpert-7709037487876820799
description: " 触发：归集商家交易流水、平台商家结算工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037487876820799"
  s2: "平台商家结算工作流"
  s3: "归集商家交易流水"
  experts: ["AGT-040"]
  source: xpert-answer-pack
---
# 归集商家交易流水

> 二级工作流「平台商家结算工作流」· 三级任务「归集商家交易流水」· tid `7709037487876820799` · 隶属专家 AGT-040 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **归集范围与流水台账完整性** — 正确识别归集期间2026-11-01至2026-11-30共30天、5阵地×5通道、13类输入流水规模：订单120笔（已支付105=有效支付101+支付缺失4，待支付8，已取消7）、支付104行、退款20行、补贴15行、券分摊24行、满减分…
2. **统一编号与跨表关联执行** — 按附件05规范统一订单号/支付单号/退款单号/补贴单号/分摊单号/结算批次号，跨表关联键正确：支付/退款/补贴/券/满减/佣金/运费/发票按订单号回链阵地，手续费按支付单号回链支付再回订单，结算/到账按批次号回链；阵地归属全部可解析，孤儿记…
3. **去重规则执行** — 正确执行去重：同一单据号+同金额+同交易时间+同阵地多行判重复，保留首条、剔除其余3行（支付单2组+退款单1组），重复组列入重复流水清单且不参与归集；归集计入与输入行数差异可完全由重复+未匹配解释。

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

- 本地安装：`cp -r xpert-skills/7709037487876820799 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037487876820799/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
