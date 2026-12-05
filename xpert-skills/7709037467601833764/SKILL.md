---
name: xpert-7709037467601833764
description: "客户流失预警与召回工作流是「客户运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖沉睡客户识别、流失特征构建、分层预警、召回触达、增量评估与方案迭代的全链路质量门禁。 触发：评估客户召回增量、客户流失预警与召回工作流、CRM数据分析师"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037467601833764"
  s2: "客户流失预警与召回工作流"
  s3: "评估客户召回增量"
  experts: ["AGT-034"]
  source: xpert-answer-pack
---
# 评估客户召回增量

> 二级工作流「客户流失预警与召回工作流」· 三级任务「评估客户召回增量」· tid `7709037467601833764` · 隶属专家 AGT-034 · 状态 ready

## 技能说明

客户流失预警与召回工作流是「客户运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖沉睡客户识别、流失特征构建、分层预警、召回触达、增量评估与方案迭代的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **增量评估口径构建正确** — 须按附件01口径：ITT按分组分析（触达失败不剔除）、复购=评估期≥1笔有效订单、自然复购基线=对照组评估期表现、基线期订单不计入增量、增量=实验组值-对照组值（等规模直接相减）、增量毛利=增量GMV×45%
2. **实验分组与样本闭合正确** — 240名客户=实验组120+对照组120；6分层（L1/L2/L3×20元券/50元券）各40人=实验20+对照20；触达台账120行=实验组数、券台账120行=实验组数
3. **自然复购基线剔除与随机化平衡正确** — 基线期2026-10-17~11-15订单仅用于平衡校验不计入增量；按失活层校验实验/对照基线复购率差异，L1/L2/L3差值均为2.5pp（≤10pp）判定平衡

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

- 本地安装：`cp -r xpert-skills/7709037467601833764 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037467601833764/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
