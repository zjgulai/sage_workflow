---
name: xpert-7709037458022108969
description: " 触发：评估会员体系贡献、会员体系与权益工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037458022108969"
  s2: "会员体系与权益工作流"
  s3: "评估会员体系贡献"
  experts: ["AGT-034", "AGT-039"]
  source: xpert-answer-pack
---
# 评估会员体系贡献

> 二级工作流「会员体系与权益工作流」· 三级任务「评估会员体系贡献」· tid `7709037458022108969` · 隶属专家 AGT-034, AGT-039 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **权益成本五项分层闭合正确** — 五项成本齐全且分层可复算：A券核销165.09万+B积分95.59万+C实物礼87.12万+D运费险21.64万+E系统分摊90.00万=459.44万元；变动项369.44万与固定项90.00万分开标注；每项给出单位成本×发放量×覆盖率口…
2. **券核销成本推导正确** — 按等级分层：银卡150,000张×20%×¥13.5=45.36万+金卡200,000张×24%×¥15=72.00万+黑卡75,000张×28%×¥17.5=36.75万+普通110,000张×16%×¥9=15.84万；发放535,00…
3. **积分成本推导正确** — 积分发放量=Σ等级(消费积分=GMV分+活跃积分=活跃数×活跃月数×30+等级积分=活跃数×活跃月数×等级月积分+活动积分池)=212,430,000分；积分成本=发放量×¥0.0045/分=95.59万；权责发生制、未兑换不冲回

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

- 本地安装：`cp -r xpert-skills/7709037458022108969 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037458022108969/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
