---
name: xpert-7709037476783132452
description: "拉新与激活工作流是「客户增长与会员运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖新客定义、获客成本测算、人群触达与激活转化的全链路质量门禁。 触发：定义目标新客人群、拉新与激活工作流、用户增长经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037476783132452"
  s2: "拉新与激活工作流"
  s3: "定义目标新客人群"
  experts: ["AGT-035", "AGT-032"]
  source: xpert-answer-pack
---
# 定义目标新客人群

> 二级工作流「拉新与激活工作流」· 三级任务「定义目标新客人群」· tid `7709037476783132452` · 隶属专家 AGT-035, AGT-032 · 状态 ready

## 技能说明

拉新与激活工作流是「客户增长与会员运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖新客定义、获客成本测算、人群触达与激活转化的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **四维评分计算正确** — 对H1~H9逐一计算意向信号分/画像适配分/渠道效率分/价值分与综合得分，公式=0.40意向信号+0.30适配+0.20渠道效率+0.10价值；H10按IS-09不参与评分不计算得分
2. **S级识别正确** — S级=H1/H2/H4三个，判定条件=综合得分≥80且意向行为合计≥8次（双条件）
3. **A级识别正确** — A级=H3/H5/H6/H7四个（不满足S级但综合分≥65且规模≥10,000）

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

- 本地安装：`cp -r xpert-skills/7709037476783132452 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037476783132452/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
