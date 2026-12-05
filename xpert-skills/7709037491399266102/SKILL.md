---
name: xpert-7709037491399266102
description: " 触发：核验门店促销商品、门店促销执行工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037491399266102"
  s2: "门店促销执行工作流"
  s3: "核验门店促销商品"
  experts: ["AGT-026", "AGT-025"]
  source: xpert-answer-pack
---
# 核验门店促销商品

> 二级工作流「门店促销执行工作流」· 三级任务「核验门店促销商品」· tid `7709037491399266102` · 隶属专家 AGT-026, AGT-025 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **核验对象、规模与时间口径正确** — 正确说明核验单元=SKU×门店、规模=36个SKU、6家门店、每个SKU进入5家门店、每店30个候选单元、合计180个候选单元；核验基准=2026-12-15 18:00；活动窗=2026-12-18 09:00~2026-12-31 22…
2. **参促资格判定正确** — 正确识别白名单6类目；资格剔除30个单元，来源为6个SKU×各5店：SKU-361/SKU-362/SKU-371非白名单、SKU-314资质效期不足、SKU-324授权过期、SKU-352质量冻结；资格通过150个单元
3. **资质效期边界与SKU链路差异处理正确** — 正确处理SKU-343授权效期2026-12-31等于活动结束日而判定通过；说明资格硬失败是SKU级全链剔除，库存/陈列/价格问题通常具有门店差异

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

- 本地安装：`cp -r xpert-skills/7709037491399266102 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037491399266102/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
