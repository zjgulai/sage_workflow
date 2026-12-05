---
name: xpert-7709037526644166419
description: " 触发：评估客户影响程度、客户投诉处理工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037526644166419"
  s2: "客户投诉处理工作流"
  s3: "评估客户影响程度"
  experts: ["AGT-037"]
  source: xpert-answer-pack
---
# 评估客户影响程度

> 二级工作流「客户投诉处理工作流」· 三级任务「评估客户影响程度」· tid `7709037526644166419` · 隶属专家 AGT-037 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **评估框架与口径正确** — 明确VIP投诉影响评估为「分项得分→影响综合分→影响等级→声誉放大→挽留测算→响应分级」六层结构；基准日2025-12-31、统计窗口2025年Q4、会员分层按近24月消费额（金牌≥30万/白金10-30万/VIP3-10万）；两层指标不混…
2. **客户价值分与分层判定正确** — 客户价值分=min(近24月消费额÷3000,100)逐一起正确（如C01=100、C02=73、C03=17、C09=12）；会员分层=金牌4家/白金6家/VIP5家与附件02一致
3. **历史投诉与媒体风险分项正确** — 历史投诉分=min(近24月投诉次数×25,100)（0次=0/1次=25/2次=50/3次=75/4次=100）；媒体风险分=min(提及量×0.1+大V×20+媒体×25+热搜×30,100)（如E01=100、E08=95、E02=8…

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

- 本地安装：`cp -r xpert-skills/7709037526644166419 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037526644166419/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
