---
name: xpert-7709037491399069494
description: " 触发：设计会员等级规则、会员体系与权益工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037491399069494"
  s2: "会员体系与权益工作流"
  s3: "设计会员等级规则"
  experts: ["AGT-034", "AGT-039"]
  source: xpert-answer-pack
---
# 设计会员等级规则

> 二级工作流「会员体系与权益工作流」· 三级任务「设计会员等级规则」· tid `7709037491399069494` · 隶属专家 AGT-034, AGT-039 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **黑卡目标人群与首年规模推导正确** — 目标池=年消费≥¥20,000会员30,000人（铂金12,000人@¥42,000+金卡高消费18,000人@¥28,000），人均年消费=(12,000×42,000+18,000×28,000)÷30,000=¥33,600，首年规模…
2. **黑卡年费定价三锚点推导与档位取值正确** — 成本锚=首年权益成本¥1,598÷(1−40%)=¥2,663；价值锚=权益价值¥3,976÷1.3=¥3,058；市场锚=竞品P50¥2,999；档位{¥1,999/¥2,999/¥3,999}中唯一落在[¥2,663,¥3,058]且=…
3. **专属权益三层设计与成本/价值测算正确** — 14项权益（服务4+权益6+身份4）逐项给出单位成本×年用量=年成本、单位价值×年用量=年价值；分层汇总服务¥254/¥1,960、权益¥1,104/¥1,296、身份¥240/¥720，合计首年¥1,598/次年¥1,470、价值¥3,9…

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

- 本地安装：`cp -r xpert-skills/7709037491399069494 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037491399069494/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
