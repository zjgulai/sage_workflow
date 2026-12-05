---
name: xpert-7709037519274364708
description: " 触发：生成商品补货建议、智能补货工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037519274364708"
  s2: "智能补货工作流"
  s3: "生成商品补货建议"
  experts: ["AGT-016"]
  source: xpert-answer-pack
---
# 生成商品补货建议

> 二级工作流「智能补货工作流」· 三级任务「生成商品补货建议」· tid `7709037519274364708` · 隶属专家 AGT-016 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **任务范围与测算口径完整性** — 正确识别专项基准日2025-11-20、大促期2025-12-04~12-15共12天、峰值窗12-11~12-13共3天、16个SKU×8品类；逐行使用大促预测倍数、常规日均销量、活动锁仓、可用库存、在途、箱规、MOQ、成本、零售价、渠道…
2. **大促需求测算准确性** — 按附件05口径复算：大促期总需求=常规日均销量×大促预测倍数×12天（ROUND取整）；峰值窗需求=总需求×30%；平台/自有渠道需求按平台需求占比拆分；全表大促总需求合计19,673件、峰值窗总需求5,903件。
3. **供给与缺口判定准确性** — 截仓前可用供给=活动锁仓库存+自有仓可用库存+在途中ETA≤自有仓收货截止日在途量；大促缺口=MAX(总需求-供给,0)；窗口外在途不得计入截仓前供给。全表3个SKU缺口=0（BB-DP-NB、BB-WP-80、BB-QI-BLK），13个…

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

- 本地安装：`cp -r xpert-skills/7709037519274364708 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037519274364708/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
