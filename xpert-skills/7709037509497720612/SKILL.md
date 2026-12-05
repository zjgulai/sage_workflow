---
name: xpert-7709037509497720612
description: " 触发：核验商品在途订单、商品下架与召回协同工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037509497720612"
  s2: "商品下架与召回协同工作流"
  s3: "核验商品在途订单"
  experts: ["AGT-020", "AGT-017"]
  source: xpert-answer-pack
---
# 核验商品在途订单

> 二级工作流「商品下架与召回协同工作流」· 三级任务「核验商品在途订单」· tid `7709037509497720612` · 隶属专家 AGT-020, AGT-017 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **核验范围与四环节口径完整** — 召回批次BP-2025-08全部30笔售出订单40件纳入核验，每单执行通知/寄回/验收/退款4环节=120核验点，未到达环节记"未到环节"
2. **通知触达核验判定正确** — 区分首波48h（27单）与二波补全（3单，11-29~12-02）口径；已触达28单触达率93.3%；RT-8028/8029三通道均失败判未触达并升级人工外呼+挂号信
3. **退回在途核验判定正确** — 已寄回22单29件；在途5单中RT-8018~8021在途2~4天判正常，RT-8022寄出11-26在途9天且11-30起无新扫描判滞留异常→工单LOG-1204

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

- 本地安装：`cp -r xpert-skills/7709037509497720612 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037509497720612/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
