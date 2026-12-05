---
name: xpert-7709037491400232758
description: " 触发：核验商品价格规则、零售定价管理工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037491400232758"
  s2: "零售定价管理工作流"
  s3: "核验商品价格规则"
  experts: ["AGT-026"]
  source: xpert-answer-pack
---
# 核验商品价格规则

> 二级工作流「零售定价管理工作流」· 三级任务「核验商品价格规则」· tid `7709037491400232758` · 隶属专家 AGT-026 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **核验范围与价格快照完整性** — 正确识别本次核验范围为2026-04-18价格快照120条，覆盖20个SKU、6个渠道、6类活动规则；逐条使用快照编号、渠道、SKU、挂牌价、活动、促销价、满减、优惠券、价保字段建立索引，无遗漏、无重复、无串项。
2. **到手价、优惠折算与净毛利计算口径** — 正确执行单件到手价=促销价-满减折算-优惠券折算；满减/优惠券仅在促销价达到门槛且金额>0时计入；净毛利额=到手价×(1-渠道扣点率)-单位成本，净毛利率=净毛利额÷到手价。促销价合计9,136.72元、满减267.00元、优惠券284.0…
3. **渠道价盘一致性核验正确** — 正确计算单条快照价盘偏离率并判定：绝对偏离率>3.000000%判价盘偏离，共4条；正确计算20个SKU跨渠道最高最低价差率，>4.000000%判跨渠道价差超宽，共5个；恰等于3%或4%均判一致。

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

- 本地安装：`cp -r xpert-skills/7709037491400232758 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037491400232758/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
