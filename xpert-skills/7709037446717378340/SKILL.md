---
name: xpert-7709037446717378340
description: " 触发：设计会员等级规则、会员体系与权益工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037446717378340"
  s2: "会员体系与权益工作流"
  s3: "设计会员等级规则"
  experts: ["AGT-034", "AGT-039"]
  source: xpert-answer-pack
---
# 设计会员等级规则

> 二级工作流「会员体系与权益工作流」· 三级任务「设计会员等级规则」· tid `7709037446717378340` · 隶属专家 AGT-034, AGT-039 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **等级数量决策论证完整** — 对4~6级候选方案逐一论证并选定5级总（普通会员+银/金/铂/钻，付费4档），给出采纳与否决理由
2. **门槛梯度双指标正确** — 各级门槛=365天有效消费USD+有效订单数双门槛：银≥$300&≥3单、金≥$900&≥6单、铂≥$2,000&≥12单、钻≥$4,500&≥20单
3. **覆盖率测算与金字塔校验** — 逐级覆盖率：钻120人(1.00%)/铂335人(2.79%)/金1,025人(8.54%)/银2,060人(17.17%)/普通8,460人(70.50%)，分母=全量会员12,000；各级覆盖率严格递减且全部落入AC-01目标带（银10…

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

- 本地安装：`cp -r xpert-skills/7709037446717378340 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037446717378340/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
