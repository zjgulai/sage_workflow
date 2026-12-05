---
name: xpert-7709037534777216809
description: " 触发：评估违规影响范围、商品与内容治理工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037534777216809"
  s2: "商品与内容治理工作流"
  s3: "评估违规影响范围"
  experts: ["AGT-045", "AGT-022"]
  source: xpert-answer-pack
---
# 评估违规影响范围

> 二级工作流「商品与内容治理工作流」· 三级任务「评估违规影响范围」· tid `7709037534777216809` · 隶属专家 AGT-045, AGT-022 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **站内传播量化准确** — 差评合计290条（基线2条/日、峰值61条11-17、峰值倍数30.5×、事件窗223条vs基线应有10条超额213条）；问大家合计80条（基线1条/日、峰值18条、事件窗61条vs5条超额56条）；投诉工单合计178件（基线3件/日、峰值…
2. **站外传播量化与去重触达估算正确** — 小红书47篇/阅读86.0万/互动4.2万；微博话题阅读152.0万/讨论8,600/转发32,000/营销号6个；黑猫投诉23件（11-18~22分布2/5/7/6/3）；自媒体2篇阅读3.1万、权威媒体0篇；曝光合计241.1万次×去重…
3. **传播半径三层分层正确且可复算** — L1直接受影响=购买去重3,691人/订单3,842单/GMV¥486,300/退货412单（10.72%）/在途28单；L2二级扩散=站内272,209人次（未购买UV214,809+收藏12,400+问大家浏览45,000）+站外675…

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

- 本地安装：`cp -r xpert-skills/7709037534777216809 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037534777216809/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
