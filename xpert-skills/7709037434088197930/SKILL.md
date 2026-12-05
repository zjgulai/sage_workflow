---
name: xpert-7709037434088197930
description: " 触发：评估客户影响程度、客户投诉处理工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037434088197930"
  s2: "客户投诉处理工作流"
  s3: "评估客户影响程度"
  experts: ["AGT-037"]
  source: xpert-answer-pack
---
# 评估客户影响程度

> 二级工作流「客户投诉处理工作流」· 三级任务「评估客户影响程度」· tid `7709037434088197930` · 隶属专家 AGT-037 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **评分模型口径正确** — 正确引用IMP-01四维权重（D1客户价值30/D2投诉历史25/D3传播半径30/D4安全敏感度15）与IMP-02分档取值；CLV=近12月GMV×0.35×留存系数（新客1.5/成长期2.5/成熟期3.0/衰退期1.0）
2. **D1客户价值维度复算准确** — 10单CLV估算值正确（W01=13440/W02=4900/W03=7770/W04=2275/W05=4200/W06=472.5/W07=10290/W08=2800/W09=467.25/W10=2135）与D1得分（30/18/2…
3. **D2投诉历史维度复算准确** — 10单D2得分正确（W01=12/W02=13/W03=15/W04=15/W05=18/W06=13/W07=22/W08=7/W09=10/W10=15），投诉率=历史投诉次数÷近12月订单数且历史投诉不含当前工单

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

- 本地安装：`cp -r xpert-skills/7709037434088197930 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037434088197930/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
