---
name: xpert-7709037467470434084
description: "客户流失预警与召回工作流是「客户运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖沉睡客户识别、流失特征构建、分层预警、召回触达、增量评估与方案迭代的全链路质量门禁。 触发：评估客户召回增量、客户流失预警与召回工作流、CRM数据分析师"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037467470434084"
  s2: "客户流失预警与召回工作流"
  s3: "评估客户召回增量"
  experts: ["AGT-034"]
  source: xpert-answer-pack
---
# 评估客户召回增量

> 二级工作流「客户流失预警与召回工作流」· 三级任务「评估客户召回增量」· tid `7709037467470434084` · 隶属专家 AGT-034 · 状态 ready

## 技能说明

客户流失预警与召回工作流是「客户运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖沉睡客户识别、流失特征构建、分层预警、召回触达、增量评估与方案迭代的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **增量评估口径构建完整且正确** — 须按附件01口径执行：有效订单=状态∈{已完成,已发货,运输中}、观察窗2026-11-08~2026-11-21、转化=窗口内≥1笔有效订单、排除72家不纳入；不得把已取消/全额退款或排除会员订单计入
2. **实验组/对照组分组与基线正确** — 实验组324人、对照组324人；9层（沉睡3×价值3）各36+36人；对照组为不触达自然复购基线
3. **增量人数与增量转化率计算正确** — 增量人数=实验组转化数-实验组人数×对照组转化率；增量转化率=实验组率-对照组率；两组转化{T_CONV_N}/{C_CONV_N}人，增量{INC_PERSONS:.0f}人、增量率{pct6(INC_RATE)}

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

- 本地安装：`cp -r xpert-skills/7709037467470434084 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037467470434084/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
