---
name: xpert-7709037470617669417
description: "商家分层经营工作流是「商家运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从\"月度商家经营指标核算\"启动，编排原子Skill并交付\"形成可复算、分层汇总、含校验标记的商家经营指标计算报告\"。 触发：计算商家经营指标、商家分层经营工作流、商家运营专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037470617669417"
  s2: "商家分层经营工作流"
  s3: "计算商家经营指标"
  experts: ["AGT-024", "AGT-021"]
  source: xpert-answer-pack
---
# 计算商家经营指标

> 二级工作流「商家分层经营工作流」· 三级任务「计算商家经营指标」· tid `7709037470617669417` · 隶属专家 AGT-024, AGT-021 · 状态 ready

## 技能说明

商家分层经营工作流是「商家运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从"月度商家经营指标核算"启动，编排原子Skill并交付"形成可复算、分层汇总、含校验标记的商家经营指标计算报告"。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **绝对与派生指标复算准确完整** — 26家商家全量复算总退款额（仅退款+退货退款）、复算净GMV（支付GMV-总退款额）、自报净GMV偏差；口径B有效20家支付GMV ¥17,938,740.00/总退款 ¥1,367,853.22/净GMV ¥16,570,886.78，口…
2. **8项核心比率复算与空值安全边界** — 逐商精确复算CTR/CVR/AOV/UPT/退款率/48h准时发货率/复购率/推广ROI 8项比率（保留2位小数）；零分母（M-024全0、M-025推广花费=0）与缺失字段（M-011缺发货、M-016缺复购）安全输出N/A，不报错不强行…
3. **分层与全池严格使用加权口径（Σ分子÷Σ分母）** — S/A/B/C四层与全池均采用「同口径有效配对商家分子之和÷分母之和」加权汇总；口径B有效全池CTR 5.88%/CVR 9.57%/AOV ¥234.35/UPT 2.37/退款率7.63%/48h准时率96.42%/复购率37.73%/…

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

- 本地安装：`cp -r xpert-skills/7709037470617669417 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037470617669417/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
