---
name: xpert-7709037514232713001
description: "客户流失预警与召回工作流是「客户运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖沉睡客户识别、流失特征构建、分层预警、召回触达、增量评估与方案迭代的全链路质量门禁。 触发：构建客户流失特征、客户流失预警与召回工作流、CRM运营专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037514232713001"
  s2: "客户流失预警与召回工作流"
  s3: "构建客户流失特征"
  experts: ["AGT-034"]
  source: xpert-answer-pack
---
# 构建客户流失特征

> 二级工作流「客户流失预警与召回工作流」· 三级任务「构建客户流失特征」· tid `7709037514232713001` · 隶属专家 AGT-034 · 状态 ready

## 技能说明

客户流失预警与召回工作流是「客户运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖沉睡客户识别、流失特征构建、分层预警、召回触达、增量评估与方案迭代的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **流失特征口径构建完整且正确** — 60客户须完成R/F/M与四类特征构建；有效订单=状态正常且冻结日前；特征窗/近90天/前90天/观察窗边界与附件01一致
2. **用量递减特征判定正确** — 用量递减率=1-近90天有效件数÷前90天有效件数；前90天=0记0不判定；命中阈值≥0.30
3. **周期漂移与复购间隔分析正确** — 平均复购间隔=（冻结日-特征窗首次有效下单日）÷有效订单数；漂移倍数=沉睡天数÷间隔；命中阈值≥1.50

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

- 本地安装：`cp -r xpert-skills/7709037514232713001 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037514232713001/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
