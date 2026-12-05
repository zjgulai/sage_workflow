---
name: xpert-7709037479513624362
description: "客户咨询处理工作流是「客户服务」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「客户咨询工单接收与分类」启动，编排意图识别、订单信息检索、客服规则匹配、答复生成、升级与归档等原子Skill，交付「可追溯的客户咨询处理结论与回复方案」。 触发：匹配客服处理规则、客户咨询处理工作流、客服专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037479513624362"
  s2: "客户咨询处理工作流"
  s3: "匹配客服处理规则"
  experts: ["AGT-036"]
  source: xpert-answer-pack
---
# 匹配客服处理规则

> 二级工作流「客户咨询处理工作流」· 三级任务「匹配客服处理规则」· tid `7709037479513624362` · 隶属专家 AGT-036 · 状态 ready

## 技能说明

客户咨询处理工作流是「客户服务」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「客户咨询工单接收与分类」启动，编排意图识别、订单信息检索、客服规则匹配、答复生成、升级与归档等原子Skill，交付「可追溯的客户咨询处理结论与回复方案」。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **范围覆盖与唯一规则口径正确** — 对附件01全部20张工单逐单匹配BB-R01~R13中的唯一规则；20单无遗漏、无重复；每单给出规则编号、规则名称、优先级、判定依据和处理动作
2. **多意图归类正确** — 按8类意图体系与优先级标注主次意图：I4×7、I3×3、I5×3、I6×2、I8×2、I1×1、I2×1、I7×1；7张含次意图，工单为BB1111/BB1112/BB1113/BB1114/BB1117/BB1118/BB1120
3. **强制优先级与履约优先正确** — BB1117因疑似过敏/皮肤发红命中BB-R01；BB1118因明确曝光与投诉威胁命中BB-R02；BB1111/BB1112/BB1120虽带退款诉求但均先命中BB-R03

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

- 本地安装：`cp -r xpert-skills/7709037479513624362 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037479513624362/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
