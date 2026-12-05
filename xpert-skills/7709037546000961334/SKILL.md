---
name: xpert-7709037546000961334
description: " 触发：核销客户回款记录、销售订单与回款工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037546000961334"
  s2: "销售订单与回款工作流"
  s3: "核销客户回款记录"
  experts: ["AGT-025", "AGT-040"]
  source: xpert-answer-pack
---
# 核销客户回款记录

> 二级工作流「销售订单与回款工作流」· 三级任务「核销客户回款记录」· tid `7709037546000961334` · 隶属专家 AGT-025, AGT-040 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **口径与范围正确** — 以附件01/02为准：核销基准日2026-01-31；对象=12张在册外币应收发票+14笔到账全覆盖；五币种USD/EUR/THB/MYR/SGD；核销粒度=外币金额；账面汇率=开票日记账汇率、实际汇率=附件02实测结汇牌价
2. **到账-发票匹配正确** — 14笔到账去向正确：一对一4票（INV-2510-001/INV-2511-003/INV-2512-006/INV-2512-007）；多对一3票（INV-2511-002=R02+R03、INV-2510-004=R05+R06、INV…
3. **发票核销状态判定正确** — 12票状态：已结清8+尾差结清1（INV-2512-011余50EUR=0.403%<0.5%且¥393.00<¥500费用化）+坏账冲销1（INV-2505-009）+部分核销存开2（INV-2506-008/INV-2512-012）；…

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

- 本地安装：`cp -r xpert-skills/7709037546000961334 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037546000961334/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
