---
name: xpert-7709037458021895977
description: " 触发：制定品牌传播主题、品牌定位与传播规划工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037458021895977"
  s2: "品牌定位与传播规划工作流"
  s3: "制定品牌传播主题"
  experts: ["AGT-029"]
  source: xpert-answer-pack
---
# 制定品牌传播主题

> 二级工作流「品牌定位与传播规划工作流」· 三级任务「制定品牌传播主题」· tid `7709037458021895977` · 隶属专家 AGT-029 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **campaign对象范围与输入闭合** — 正确识别本题对象是棉朵BloomBaby2026年618大促campaign主题制定，完整建立12个候选主题、8个竞品同期主题、3个促销机制、6个投放渠道和96组候选×竞品避让矩阵，无遗漏、无重复、无串项。
2. **618节日心智借势与年度主题区隔** — 正确把618大促心智拆分为囤货省心、夏季焕新、比价满减、赠品试用、会员权益，并明确本题是2026-05-20至2026-06-18的短周期转化型campaign主题，不是全年贯穿的年度品牌大主题。
3. **候选主题量化评分与入围门槛** — 按节日心智30%、品牌一致20%、机制耦合25%、渠道适配15%、合规清晰10%计算加权原始分，再扣除最高相似度×12分和合规风险点×5分；正确得到主主题“轻柔一夏，安心囤货季”90.20分，第一备选“柔软囤货，安心过夏天”85.90分，第…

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

- 本地安装：`cp -r xpert-skills/7709037458021895977 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037458021895977/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
